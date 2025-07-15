<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : 請求書のプレビュー画面を表示
'*  備考            :
'*  更新履歴        : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*                  : Rev 23.11.10 【保守対応】V2A9-974 【FC請求】課金対象仕入先で紐づいていない仕入先が請求書に表示される(help-10498) by tamura
'*                  : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'*                  : Rev 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403） by 戸田
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GO_STYLESHEET %>">
<title>請求書　プレビュー</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
// ボタン有効化
function asEnableButtons()
{
	window.opener.parent.fraCommand.asEnableButtons();
}
-->
</script>
<%
Response.Buffer = TRUE 

'定数
' agZerData用INDEX
Const ZER_YUUBIN	= 0	'請求元郵便番号
Const ZER_SHOZAI1	= 1	'請求元住所１(or 項目1)
Const ZER_SHOZAI2	= 2	'請求元住所２(or 項目2)
Const ZER_TEL		= 3	'請求元電話番号
Const ZER_FAX		= 4	'請求元FAX番号
Const ZER_MEISHOU	= 5	'請求元名称(or 項目3)
Const ZER_GINKOU	= 6	'振込先銀行
Const ZER_SITEN		= 7	'振込先支店
Const ZER_SYUBETU	= 8	'振込先種別
Const ZER_KOUZA		= 9	'振込口座
Const ZER_ZEECD		= 10'請求先企業CD
Const ZER_BOLDFLG1	= 11'項目太字ﾌﾗｸﾞ1(0:太字なし, 1:太字あり)
Const ZER_BOLDFLG2	= 12'項目太字ﾌﾗｸﾞ2(0:太字なし, 1:太字あり)
Const ZER_BOLDFLG3	= 13'項目太字ﾌﾗｸﾞ3(0:太字なし, 1:太字あり)
Const ZER_INPUTFLG	= 14'項目入力ﾌﾗｸﾞ(0:入力なし, 1:入力あり)
Const ZER_INVOICENUMBER	= 15'適格請求書発行事業者登録番号
' agZeeData用INDEX
Const ZEE_SEIKYUCD		    = 0	'請求書番号
Const ZEE_YUUBIN		    = 1	'請求先郵便番号
Const ZEE_SHOZAI1		    = 2	'請求先住所１
Const ZEE_SHOZAI2		    = 3	'請求先住所２
Const ZEE_TEL			    = 4	'請求先電話番号
Const ZEE_FAX			    = 5	'請求先FAX番号
Const ZEE_MEISHOU		    = 6	'請求先名称
Const ZEE_SEIKYU_SHIMEBI	= 7	'請求締日
' agKingakuData用INDEX
Const KINGAKU_SEIKYUCD	= 0		'請求書番号
Const KINGAKU_SIMEBI	= 1		'請求締日
Const KINGAKU_ZEECD		= 2		'請求先企業CD
Const KINGAKU_ZENKAI	= 3		'前回請求額
Const KINGAKU_NYUKIN	= 4		'入金額
Const KINGAKU_CHOSEI	= 5		'調整額
Const KINGAKU_KONKAI	= 6		'今回請求額
Const KINGAKU_KONZEI	= 7		'今回請求消費税額
Const KINGAKU_ZENSIMEBI	= 8		'前回締日
Const KINGAKU_FCSIMEBI	= 9		'M_FC管理2023.締日
Const KINGAKU_SIMEBIRPT	= 10	'請求締日レポート用文字列
Const KINGAKU_SABIKI	= 11	'差引繰越金額
Const KINGAKU_SEIKYUKEI	= 12	'今回請求額
Const KINGAKU_SIHARAIBIRPT	= 13'請求締日レポート用文字列
Const KINGAKU_TESUURYO	= 14	'振込手数料
' agShiireZeiData用INDEX
Const SHIIREZEI_SEIKYUCD	= 0	'請求書番号
Const SHIIREZEI_TENPOCD		= 1	'店舗CD
Const SHIIREZEI_SHIIRECD	= 2	'仕入先CD
Const SHIIREZEI_HIDUKE		= 3	'日付
Const SHIIREZEI_GYONO		= 4	'行番号
Const SHIIREZEI_KINGAKU		= 5	'請求金額
Const SHIIREZEI_SHOHIZEI	= 6	'消費税
Const SHIIREZEI_KUBUN		= 7	'明細区分
' agSeikyuGokeiData用INDEX
Const SEIKYUKEI_SEIKYUCD	= 0	'請求書番号
Const SEIKYUKEI_TENPOCD		= 1	'店舗CD
Const SEIKYUKEI_HIDUKE		= 2	'日付
Const SEIKYUKEI_GYONO		= 3	'行番号
Const SEIKYUKEI_KOUMOKU		= 4	'請求項目
Const SEIKYUKEI_KINGAKU		= 5	'請求金額
Const SEIKYUKEI_SHOHIZEI	= 6	'消費税
Const SEIKYUKEI_KUBUN		= 7	'明細区分

'Request変数
Dim agstrHidDateTime	'システム日時（再発行時のワーク検索用）
Dim agintHakkoKbn		'発行区分

'ActiveReport用変数（必ずグローバル）
Dim rptServer
Dim fName
Dim bHeaderAdded

'変数
Dim agstrSystemDate		'システム日時
Dim agSeikyuNoList()	'請求書番号リスト
Dim agSeikyuYMList()	'請求年月リスト
Dim agstrSeikyuNo		'請求書番号リスト
Dim agFCZeeList()	    'FCｼﾞｰ企業CDリスト
Dim agSeikyusyoKbnList()'請求書区分リスト
Dim agintSeikyusyoKbn   '請求書区分
Dim agstrSeikyuYM		'請求年月
Dim agSyuturyokuTani	'出力単位
Dim agintDenpyoTani		'伝票単位
Dim agintHeader  		'2頁目以降のﾍｯﾀﾞｰ
Dim agstrPreview        '発行日
Dim agIntHeaderNoneFlg  '2頁目以降か(1:2頁目以降)
Dim agIntMaxGyosuu      '最大行数

Const agintGokeiDenpyo = 1
						'合計出力単位（伝票）※明細表示時の伝票計は必ず出力
Dim agintGokeiHiduke	'合計出力単位（日付）
Dim agintGokeiShiire	'合計出力単位（仕入先）
Dim agintGokeiTenpo		'合計出力単位（店舗）
Dim agPageKey			'改頁Key
Dim agZerData()			'請求元企業情報格納テーブル(OUT)
Dim agZeeData()			'請求先企業情報格納テーブル(OUT)
Dim agKingakuData()		'請求書金額データ格納テーブル(OUT)
Dim agShiireZeiData()	'仕入消費税データ格納テーブル(OUT)
Dim agSeikyuGokeiData()	'請求合計データ格納テーブル(OUT)
Dim agShiireZeiCount	'仕入消費税データ件数

Dim agMFcTbl()          'M_FC管理2023データ格納テーブル

'請求書レポート発行用のワーク作成で使用する定数・変数
'(afCreateWkData,afInsertGokeiData,afInsertBlankData,afInsertBlankLine等)
Const MAX_GYOSUU = 43	'レポート1ページでの行数
Const MAX_GYOSUU2 = 61	'レポート1ページでの行数(2ページ目以降※ヘッダなしの場合)
Const KEY_DENPYO = 0
Const KEY_HIDUKE = 1
Const KEY_SHIIRE = 2
Const KEY_TENPO  = 3
Const KEY_KIGYO  = 4
Const KEY_NYUKIN = 5
Const KEY_SEIKYU = 6
Const KEY_NEBIKI = 7
Const KEY_TOTAL  = 8
Const IRE_HIDUKE = 9
Const IRE_TENPO  = 10
Const SEI_HIDUKE = 11
Const SEI_TENPO  = 12
Const KEY_ROYAL  = 13
Const IRE_TENPOHYOUJUN  = 14 '店舗毎の仕入額の標準税率額の格納先のインデックス
Const IRE_TENPOKEIGEN  = 15 '店舗毎の仕入額の軽減税率額の格納先のインデックス
Const IRE_TENPOHIKAZEI  = 16 '店舗毎の仕入額の非課税額の格納先のインデックス

Dim apDenpyoNum(16)		'伝票枚数
Dim apKingaku(16)		'金額
Dim apShohizei(16)		'消費税
Dim apZeikomi(16)		'税込金額
Dim apCommonSql			'SQL文（共通部分）
Dim apintRoyalFlg       'ロイヤリティ出力ﾌﾗｸﾞ（0:出力しない 1:出力する）

Dim apintPageTenpo		'店舗改頁
Dim apintPageSiiresaki	'仕入先改頁
Dim apintPageSaisyukei	'最終計改頁

Dim apGokeiHidukeNoneFlg	'合計行日付表示不要ﾌﾗｸﾞ
Dim apStartReducedTaxRateFlg        '軽減税率開始ﾌﾗｸﾞ
Dim apstrStartDateReducedTaxRate    '軽減税率開始日
Dim apstrInvoiceStartDate           '適格請求書開始日
Dim apstrStandardTaxRate            '新消費税率（標準税率）
 
Dim apIntSeikyuTaxCalcMethod '請求消費税計算方法
Dim apIntShiireTaxCalcUnit   '仕入分消費税計算単位
Dim apSeikyuShimebi          '請求締日

Dim apTenpoUnitTenpoCd '請求書出力単位が店舗単位の場合の請求書の店舗CD
Dim apTenpoSeikyuUriageGokeiLabelDelete ''売上金額合計ラベル消去用、詳細は後述（afInsertGokeiData）

	call asMain()
	
sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xFlgReView
Dim xIndex      'ループ変数
Dim xMinShimebi '最小請求締日
Dim xMaxShimebi '最大請求締日
Dim xTempFormat '新旧フォーマット一時退避用

	xFlgReView = False
    xMinShimebi = ""
    xMaxShimebi = ""
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' Request変数取得
	agstrHidDateTime = Request("hidDateTime")
	agintHakkoKbn = afGetRequestInt("hidHakkoKbn", 0, 1)
	agstrPreview = Request("hidPreview")
	
	if Err.Number <> 0 then
		call asDisplayMsg(Err.Number)
		exit sub
	end if
	agstrSystemDate = Request("hidSystemDate")
	if agstrSystemDate = "" then
		' システム日付
		agstrSystemDate = cfSetDatetime()
	else
		xFlgReView = True
		agintDenpyoTani = CInt(Request("hidDenpyoTani"))
		agintHeader = CInt(Request("hidHeader"))
	end if
%>
<script Language="JavaScript">
<!--
// 再プレビュー用
function afPreview()
{
	frmPreview.hidPage.value = opener.parent.fraCommand.csGetCookie('hidPage');
	frmPreview.hidDate.value = opener.parent.fraCommand.csGetCookie('hidDate');
	frmPreview.hidTime.value = opener.parent.fraCommand.csGetCookie('hidTime');
	frmPreview.submit();
}
-->
</script>
<form action="crw.asp" method="POST" name="frmPreview" onsubmit="return false" target="_self">
	<input type="hidden" name="hidPage" value="<% =Request("hidPage") %>">
	<input type="hidden" name="hidDate" value="<% =Request("hidDate") %>">
	<input type="hidden" name="hidTime" value="<% =Request("hidTime") %>">
	<input type="hidden" name="hidDateTime" value="<% =agstrHidDateTime %>">
	<input type="hidden" name="hidHakkoKbn" value="<% =agintHakkoKbn %>">
	<input type="hidden" name="hidSystemDate" value="<% =agstrSystemDate %>">
	<input type="hidden" name="hidPreview" value="<% =agstrPreview %>">
</form>
<%
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	' 再プレビュー時はワークを流用する
	if xFlgReView then
    	
        '再プレビュー時に必要な情報の取得
        ' DB接続
	    if Not(cfConnectDatabase) then
		    call asDisplayMsg(200)
		    exit sub
	    end if
        
        '操作監視履歴(検索開始)
	    if PG_KANSHI="ON" then
		    call cfSrchWriteLog(False,agstrSystemDate)
	    end if

        ' ワークから対象請求番号、請求書区分 等を取得
	    if Not(afGetWkData) then
		    if PG_KANSHI="ON" then
			    call cfSrchWriteEndLog(False,agstrSystemDate)
		    end if
		    call cfCloseDatabase
		    exit sub
	    end if
        
        ' 請求先企業情報を取得
	    if Not(afGetZeeData) then
		    if PG_KANSHI="ON" then
			    call cfSrchWriteEndLog(False,agstrSystemDate)
		    end if
		    call cfCloseDatabase
		    exit sub
	    end if    

        ' 請求書金額データを取得
	    if Not(afGetKingakuData) then
		    if PG_KANSHI="ON" then
			    call cfSrchWriteEndLog(False,agstrSystemDate)
		    end if
		    call cfCloseDatabase
		    exit sub
	    end if

        'M_FC管理2023データの取得
        if Not(afGetMFcData) then
    	    if PG_KANSHI="ON" then
			    call cfSrchWriteEndLog(False,agstrSystemDate)
		    end if
		    call cfCloseDatabase
		    exit sub
	    End If

        call cfCloseDatabase

		' レポート表示
		call afOpenRpt      

		exit sub
	end if
	
	' DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(200)
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	' 操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(False,agstrSystemDate)
	end if

	' ワークから対象請求番号、請求書区分 等を取得
	if Not(afGetWkData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	' 請求元企業情報を取得
	'（請求書番号,請求元郵便番号,請求元住所１,請求元住所２,請求元電話番号,請求元FAX番号,振込先銀行,振込先支店,振込口座）
	if Not(afGetZerData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	' 請求先企業情報を取得
	'（請求先郵便番号,請求先住所１,請求先住所２,請求先電話番号,請求先FAX番号,請求先名称）
	if Not(afGetZeeData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	' 請求書金額データを取得
	'（請求書番号,請求締日,FCｵｰﾅｰ企業CD,前回残高,入金額,調整額,今回請求金額,今回請求消費税額）
	'（前回残高 - 入金額 - 調整額 => 差引繰越金額, 差引繰越金額 + 今回請求金額 + 今回請求消費税額 => 今回請求額合計）
	if Not(afGetKingakuData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'仕入消費税データ、請求合計データを取得
	'（請求書番号,店舗CD,仕入先CD,日付,行番号,請求金額,消費税,明細区分）
	'（請求書番号,日付,行番号,請求項目,請求金額,消費税,明細区分）
	if Not(afGetGokeiData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
    ' M_ｺﾝﾄﾛｰﾙ情報取得
	If Not afGetMControlData Then 
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	End If

    ' 新旧フォーマット判断
    ' 出力対象のうち、請求締日と最大最小でそれぞれ判定。新旧混在はＮＧとする。
    For xIndex=0 To UBound(agZeeData,2)
        If xMinShimebi = "" Or xMinShimebi > agZeeData(ZEE_SEIKYU_SHIMEBI, xIndex) Then
            xMinShimebi = agZeeData(ZEE_SEIKYU_SHIMEBI, xIndex)
        End If
        If xMaxShimebi = "" Or xMaxShimebi < agZeeData(ZEE_SEIKYU_SHIMEBI, xIndex) Then
            xMaxShimebi = agZeeData(ZEE_SEIKYU_SHIMEBI, xIndex)
        End If
    Next
    apStartReducedTaxRateFlg = xMinShimebi >= apstrStartDateReducedTaxRate
    If apStartReducedTaxRateFlg <> (xMaxShimebi >= apstrStartDateReducedTaxRate) Then
        '新旧フォーマット混在エラー
%>
<script language="javascript">
<!--
    alert("軽減税率開始前と後の帳票が指定されているため出力できません。再度条件を指定してください。");
    window.close();
    asEnableButtons();  <%'帳票出力を中止し、発行ボタンの活性状態を元に戻す'%>
//-->
</script>
<%
        Exit Sub
    End If

    'M_FC管理2023データの取得
    if Not(afGetMFcData) then
    	if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	End If

	' ワーク作成
	if Not(afCreateWkData) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
	' FC管理マスタからの銀行情報更新
	if Not(afBankDataUpdate) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
	' 発行処理
	if Not(afSeikyushoHakkou) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(False,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	' DB接続解除
'	call cfCloseDatabase
	
	' レポート表示
	if Not(afOpenRpt) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(True,agstrSystemDate)
		end if
		call cfCloseDatabase
		exit sub
	end if
	
	call cfCloseDatabase
End Sub


function afOpenRpt()
'************************************************************************
'*  関数名      : function afOpenRpt()
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql
Dim xobjSvf			'帳票エンジン
Dim xIdx
Dim xIdx2
Dim xMFcIdx
Dim xFirstOutput

On Error Resume Next
	
	afOpenRpt = false
	
	'SVF作成
	'★★★★ここから★★★★★
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    Dim xDictionary
    Set xDictionary = CreateObject("Scripting.Dictionary")

    xDictionary.Add "gor015_1.xml",""
    xDictionary.Add "gor015_2.xml",""
    xDictionary.Add "gor015_3.xml",""
    xDictionary.Add "gor015_4.xml",""
    xDictionary.Add "gor015_5.xml",""
    xDictionary.Add "gor015_6.xml",""
    xDictionary.Add "gor015_7.xml",""
    xDictionary.Add "gor015_8.xml",""
    xDictionary.Add "gor015_9.xml",""
    xDictionary.Add "gor015_10.xml",""
    xDictionary.Add "gor015_11.xml",""
    xDictionary.Add "gor015_12.xml",""
    xDictionary.Add "gor015_13.xml",""
    xDictionary.Add "gor015_14.xml",""

    '請求書番号毎のSVFレイアウトファイルを決定
    For xIdx=0 to UBound(agSeikyuNoList,1)
       For xIdx2=0 to UBound(agMFcTbl,2)
            'M_FC管理2023の取得結果の中から、処理対象のFCｼﾞｰ企業CDのレコード（のインデックス）を検索
            If CLng(agMFcTbl(12,xIdx2)) = CLng(agFCZeeList(xIdx)) Then
                xMFcIdx = xIdx2
                Exit For
            End If
        Next

        'SVFレイアウトファイル毎に出力する請求書番号を保持
        '2頁目以降のヘッダ表示＝無し
	    If CStr(agMFcTbl(11,xMFcIdx))="0" then
            '請求書区分 = 1:一括
            If CLng(agSeikyusyoKbnList(xIdx)) = 1 Then
	    	    select case agMFcTbl(4,xMFcIdx) '伝票単位
	    		    case 0	'伝票単位:明細
	    			    xDictionary("gor015_4.xml") = xDictionary("gor015_4.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 1	'伝票単位:伝票
	    			    xDictionary("gor015_5.xml") = xDictionary("gor015_5.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 2	'伝票単位:合計
	    			    xDictionary("gor015_6.xml") = xDictionary("gor015_6.xml") & agSeikyuNoList(xIdx) & ","
	    	    end select
            '請求書区分 = 2:仕入分のみ 3:仕入分以外のみ
            Else 
                select case agMFcTbl(4,xMFcIdx) '伝票単位
	    		    case 0	'伝票単位:明細
	    			    xDictionary("gor015_10.xml") = xDictionary("gor015_10.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 1	'伝票単位:伝票
	    			    xDictionary("gor015_11.xml") = xDictionary("gor015_11.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 2	'伝票単位:合計
                        If CLng(agSeikyusyoKbnList(xIdx)) = 2 Then
                            '請求書区分：2:仕入分のみ
	    			        xDictionary("gor015_12.xml") = xDictionary("gor015_12.xml") & agSeikyuNoList(xIdx) & ","
                        Else
                            '請求書区分：3:仕入分以外のみ
                            xDictionary("gor015_14.xml") = xDictionary("gor015_14.xml") & agSeikyuNoList(xIdx) & ","
                        End If
	    	    end select      
            End If
        '2頁目以降のヘッダ表示＝有り
	    Else
            '請求書区分 = 1:一括
            If CLng(agSeikyusyoKbnList(xIdx)) = 1 Then
	    	    select case agMFcTbl(4,xMFcIdx) '伝票単位
	    		    case 0	'伝票単位:明細
	    			    xDictionary("gor015_1.xml") = xDictionary("gor015_1.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 1	'伝票単位:伝票
	    			    xDictionary("gor015_2.xml") = xDictionary("gor015_2.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 2	'伝票単位:合計
	    			    xDictionary("gor015_3.xml") = xDictionary("gor015_3.xml") & agSeikyuNoList(xIdx) & ","
	    	    end select
            '請求書区分 = 2:仕入分のみ 3:仕入分以外のみ
            Else 
                select case agMFcTbl(4,xMFcIdx) '伝票単位
	    		    case 0	'伝票単位:明細
	    			    xDictionary("gor015_7.xml") = xDictionary("gor015_7.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 1	'伝票単位:伝票
	    			    xDictionary("gor015_8.xml") = xDictionary("gor015_8.xml") & agSeikyuNoList(xIdx) & ","
	    		    case 2	'伝票単位:合計
                        If CLng(agSeikyusyoKbnList(xIdx)) = 2 Then
                            '請求書区分：2:仕入分のみ
	    			        xDictionary("gor015_9.xml") = xDictionary("gor015_9.xml") & agSeikyuNoList(xIdx) & ","
                        Else
                            '請求書区分：3:仕入分以外のみ
                            xDictionary("gor015_13.xml") = xDictionary("gor015_13.xml") & agSeikyuNoList(xIdx) & ","
                        End If
	    	    end select
            End If
	    End if
    Next

    Dim xDicKey
    For Each xDicKey In xDictionary
        '末尾の文字（カンマ）を削除
        xDictionary(xDicKey) = Left(xDictionary(xDicKey), Len(xDictionary(xDicKey)) - 1)
    Next

    'SVFレイアウトXML毎に処理
    For xIdx=0 to xDictionary.Count - 1  
        If xIdx = 0 Then
            xFirstOutput = True
        End If

        If xDictionary.Items()(xIdx) <> "" Then
            'XMLファイル毎に保持された請求書番号を条件にSQLを発行
            xSql = "SELECT SVO_FC請求書発行2023.*"
            xSql = xSql & " FROM SVO_FC請求書発行2023 WITH (NOLOCK)"
	        xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	        xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
            xSql = xSql & " AND 請求書番号 IN(" & xDictionary.Items()(xIdx) & ")"
	        xSql = xSql & " ORDER BY 請求書番号,表示順"

            '帳票エンジンのオブジェクト生成
	        Set xobjSvf = New SvfAccessor
            'SVFレイアウトXMLの指定
            xobjSvf.pLayoutFileName = xDictionary.Keys()(xIdx)
    	    'データ抽出SQL
	        xobjSvf.pSql = xSql
	    
	        '出力日時を指定
	        agstrPreview = agstrPreview & right(cfSetDatetime(),9)
	        xobjSvf.SetOutputDateTime(agstrPreview)
	    
	        '出力形式(ページ,日付,時間)
	        xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	    
	        '帳票出力処理実行
	        fName = xobjSvf.Execute()
	        bRunSuccess = (fName <> "")
	        iWhichRpt = CInt(Request.QueryString("cboReport"))
	    
	        'オブジェクトの破棄
	        Set xobjSvf = Nothing
        
            Response.Write "</span>"

%>
<script language="javascript">
<!--
    asEnableButtons();
    frmPreview.hidPreview.value = "<% =agstrPreview %>";
    //-->
</script>
<%

            '帳票表示HTMLの生成
	        If bRunSuccess Then
                If xFirstOutput = True then  
	    	        Call SendActiveXHTML_PDF(True,"afPreview();")
                    xFirstOutput = False
                Else
                    Call SendActiveXHTML_PDF(False,"")
                End If
	        Else
	    	    Call SendRunReportError()
	        End If  
        End If
    Next

    '☆☆☆　Satus表示　☆☆☆☆
    Call csClsPGSTATUS()
    '☆☆☆　Satus表示　☆☆☆☆

    '操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
 	
    Call CloseAndCleanup()
	
	afOpenRpt = true
	
end function


function afGetWkData
'************************************************************************
'*  関数名      : function afGetWkData()
'*  版数        : 001
'*  機能概要    : ワークデータ取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim aplngSeikyuNoTbl()	'請求書番号格納テーブル(OUT)
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xIdx		'一時INDEX
	
	afGetWkData = false
	
	xSql = "SELECT 請求書番号,請求年月,発行日,請求書区分,FCｼﾞｰ企業CD"
	xSql = xSql & " FROM SVO_FC請求書再発行2023"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrHidDateTime & "'"
	xSql = xSql & " AND 出力区分=1"
	
	select case cfMkArraySearchData(xSql,xRecCont,aplngSeikyuNoTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1004)
		call csOutputLogTxt(err.number, "afGetWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2004)
		exit function
	end select
	
	ReDim agSeikyuNoList(UBound(aplngSeikyuNoTbl,2))
	ReDim agSeikyuYMList(UBound(aplngSeikyuNoTbl,2))

    ReDim agFCZeeList(UBound(aplngSeikyuNoTbl,2))
    ReDim agSeikyusyoKbnList(UBound(aplngSeikyuNoTbl,2))

	for xIdx=0 to UBound(aplngSeikyuNoTbl,2)
		agstrSeikyuNo = agstrSeikyuNo & aplngSeikyuNoTbl(0,xIdx) & ","
		agSeikyuNoList(xIdx) = aplngSeikyuNoTbl(0,xIdx)
		agSeikyuYMList(xIdx) = aplngSeikyuNoTbl(1,xIdx)
        agSeikyusyoKbnList(xIdx) = aplngSeikyuNoTbl(3,xIdx)
        agFCZeeList(xIdx) = aplngSeikyuNoTbl(4,xIdx)
	next

	'最終文字のカット
	agstrSeikyuNo = left(agstrSeikyuNo,len(agstrSeikyuNo)-1)
	
	'発行日
	agstrPreview = aplngSeikyuNoTbl(2,0)
	
	afGetWkData = true
	
end function


function afGetZerData
'************************************************************************
'*  関数名      : function afGetZerData()
'*  版数        : 001
'*  機能概要    : 請求元企業情報を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetZerData = false
	
''	xSql = "SELECT 所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,企業名称,銀行名,支店名,預金種別,口座番号"
''	xSql = xSql & " FROM M_企業"
''	xSql = xSql & " LEFT JOIN M_銀行"
''	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行.銀行CD"
''	xSql = xSql & " LEFT JOIN M_銀行支店"
''	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行支店.銀行CD"
''	xSql = xSql & " AND M_企業.取引銀行支店CD = M_銀行支店.銀行支店CD"
''	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & " 所在地郵便番号"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 所在地1"
	xSql = xSql & "           ELSE ISNULL(M_FC管理2023.項目1,'') END AS 所在地1"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 所在地2"
	xSql = xSql & "           ELSE ISNULL(M_FC管理2023.項目2,'') END AS 所在地2"
	xSql = xSql & ",電話番号"
	xSql = xSql & ",FAX番号"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 企業名称"
	xSql = xSql & "           ELSE ISNULL(M_FC管理2023.項目3,'') END AS 企業名称"
	xSql = xSql & ",銀行名"
	xSql = xSql & ",支店名"
	xSql = xSql & ",M_企業.預金種別"
	xSql = xSql & ",M_企業.口座番号"
	xSql = xSql & ",M_FC管理2023.FCｵｰﾅｰ企業CD"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 0"
	xSql = xSql & "           ELSE M_FC管理2023.項目太字ﾌﾗｸﾞ1 END AS 項目太字ﾌﾗｸﾞ1"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 0"
	xSql = xSql & "           ELSE M_FC管理2023.項目太字ﾌﾗｸﾞ2 END AS 項目太字ﾌﾗｸﾞ2"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 1"
	xSql = xSql & "           ELSE M_FC管理2023.項目太字ﾌﾗｸﾞ3 END AS 項目太字ﾌﾗｸﾞ3"
	xSql = xSql & ",CASE WHEN (ISNULL(M_FC管理2023.項目1,'')='' AND ISNULL(M_FC管理2023.項目2,'')='' AND ISNULL(M_FC管理2023.項目3,'')='')"
	xSql = xSql & "           THEN 0"
	xSql = xSql & "           ELSE 1 END AS 項目入力ﾌﾗｸﾞ"
    xSql = xSql & ",M_企業修正.適格請求書発行事業者登録番号"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " LEFT JOIN M_銀行"
	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行.銀行CD"
	xSql = xSql & " LEFT JOIN M_銀行支店"
	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行支店.銀行CD"
	xSql = xSql & " AND M_企業.取引銀行支店CD = M_銀行支店.銀行支店CD"
	xSql = xSql & " LEFT JOIN M_FC管理2023"
	xSql = xSql & " ON M_FC管理2023.企業CD = M_企業.企業CD"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "      SELECT 企業CD,適格請求書発行事業者登録番号 FROM M_企業修正 "
    xSql = xSql & "      ) AS M_企業修正 ON M_企業修正.企業CD = M_企業.企業CD"
	xSql = xSql & " WHERE M_企業.企業CD = " & Session("wk_ComCD")
	
'DEBUG用
'Response.Write vbCRLF & "<br>ZerData<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agZerData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1005)
		call csOutputLogTxt(err.number, "afGetZerData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2005)
		exit function
	end select
	
	afGetZerData = true
	
end function


function afGetZeeData
'************************************************************************
'*  関数名      : function afGetZeeData()
'*  版数        : 001
'*  機能概要    : 請求先企業情報を取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetZeeData = false
	
    xSql = "SELECT O_FC請求書2023.請求書番号"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN W_FC管理_店舗単位.請求先郵便番号 "
	xSql = xSql & "   ELSE ISNULL(W_FC管理.請求先郵便番号, W_企業.所在地郵便番号)"
    xSql = xSql & "   END AS 請求先郵便番号"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN W_FC管理_店舗単位.請求先住所１ "
	xSql = xSql & "   ELSE CASE WHEN W_FC管理.請求先郵便番号 IS NULL THEN W_企業.所在地1 ELSE W_FC管理.請求先住所１ END"
    xSql = xSql & "   END AS 請求先住所１"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN W_FC管理_店舗単位.請求先住所２ "
	xSql = xSql & "   ELSE CASE WHEN W_FC管理.請求先郵便番号 IS NULL THEN W_企業.所在地2 ELSE W_FC管理.請求先住所２ END"
    xSql = xSql & "   END AS 請求先住所２"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN W_FC管理_店舗単位.請求先電話番号"
	xSql = xSql & "   ELSE ISNULL(W_FC管理.請求先電話番号, W_企業.電話番号) "
    xSql = xSql & "   END AS 請求先電話番号"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN W_FC管理_店舗単位.請求先FAX"
	xSql = xSql & "   ELSE CASE WHEN W_FC管理.請求先FAX IS NULL THEN W_企業.FAX番号 ELSE W_FC管理.請求先FAX END"
    xSql = xSql & "   END AS 請求先FAX番号"
    xSql = xSql & " ,CASE WHEN W_FC管理.請求書出力単位 = 1 AND W_FC管理_店舗単位.請求書情報設定使用区分 = 1"
    xSql = xSql & "     THEN ISNULL(W_FC管理_店舗単位.請求書名称, W_企業.企業名称 + W_FC管理_店舗単位.店舗名称)"
	xSql = xSql & "   ELSE ISNULL(W_FC管理.請求書名称, W_企業.企業名称) "
    xSql = xSql & "   END AS 請求先名称 "
    xSql = xSql & ",ISNULL(RIGHT(dbo.fn_GetGetsudoHanni2(LEFT(O_FC請求書2023.請求締日, 7), RIGHT(O_FC請求書2023.請求締日, 2), 1), 10), '') AS 請求締日"
	xSql = xSql & " FROM O_FC請求書2023"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,企業名称 FROM M_企業) W_企業"
	xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_企業.企業CD"
	xSql = xSql & " LEFT JOIN ("
    xSql = xSql & "    SELECT [FCｵｰﾅｰ企業CD]"
    xSql = xSql & "       ,[請求書出力単位]"
	xSql = xSql & "       ,CASE 請求先郵便番号 WHEN '' THEN NULL ELSE 請求先郵便番号 END AS 請求先郵便番号"
	xSql = xSql & "       ,CASE 請求先住所１ WHEN '' THEN NULL ELSE 請求先住所１ END AS 請求先住所１"
	xSql = xSql & "       ,CASE 請求先住所２ WHEN '' THEN NULL ELSE 請求先住所２ END AS 請求先住所２"
	xSql = xSql & "       ,CASE 請求先電話番号 WHEN '' THEN NULL ELSE 請求先電話番号 END AS 請求先電話番号"
	xSql = xSql & "       ,CASE 請求先FAX番号 WHEN '' THEN NULL ELSE 請求先FAX番号 END AS 請求先FAX"
	xSql = xSql & "       ,CASE 請求書名称 WHEN '' THEN NULL ELSE 請求書名称 END AS 請求書名称"
	xSql = xSql & "    FROM M_FC管理2023"
    xSql = xSql & "    WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & ") W_FC管理"
	xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_FC管理.[FCｵｰﾅｰ企業CD]"
    xSql = xSql & " LEFT JOIN ( "
    xSql = xSql & "    SELECT"
    xSql = xSql & "       [M_FC管理2023_店舗単位].[FCｵｰﾅｰ企業CD]"
    xSql = xSql & "       ,[M_店舗].[店舗CD]"
    xSql = xSql & "       ,[店舗名称]"
    xSql = xSql & "       ,[請求書情報設定使用区分]"
    xSql = xSql & "       ,CASE 請求先郵便番号 WHEN '' THEN NULL ELSE 請求先郵便番号 END AS 請求先郵便番号"
	xSql = xSql & "       ,CASE 請求先住所１ WHEN '' THEN NULL ELSE 請求先住所１ END AS 請求先住所１"
	xSql = xSql & "       ,CASE 請求先住所２ WHEN '' THEN NULL ELSE 請求先住所２ END AS 請求先住所２"
	xSql = xSql & "       ,CASE 請求先電話番号 WHEN '' THEN NULL ELSE 請求先電話番号 END AS 請求先電話番号"
	xSql = xSql & "       ,CASE 請求先FAX番号 WHEN '' THEN NULL ELSE 請求先FAX番号 END AS 請求先FAX"
	xSql = xSql & "       ,CASE 請求書名称 WHEN '' THEN NULL ELSE 請求書名称 END AS 請求書名称"
    xSql = xSql & "    FROM [M_FC管理2023_店舗単位]"
    xSql = xSql & "    LEFT JOIN [M_店舗] WITH(NOLOCK)"
    xSql = xSql & "      ON ("
    xSql = xSql & "          [M_店舗].[FCｻﾞｰ企業CD] = [M_FC管理2023_店舗単位].[企業CD]  "
    xSql = xSql & "     AND  [M_店舗].[企業CD] = [M_FC管理2023_店舗単位].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "         ) OR ("
    xSql = xSql & "          [M_店舗].[企業CD] = [M_FC管理2023_店舗単位].[企業CD]"
    xSql = xSql & "          AND [M_店舗].[FCｵｰﾅｰ企業CD] = [M_FC管理2023_店舗単位].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "         ) "
    xSql = xSql & "     AND [M_FC管理2023_店舗単位].[店舗CD] = [M_店舗].[店舗CD] "
    xSql = xSql & "    WHERE [M_FC管理2023_店舗単位].[企業CD] = " & Session("wk_ComCD")
    xSql = xSql & " ) W_FC管理_店舗単位"
    xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_FC管理_店舗単位.[FCｵｰﾅｰ企業CD] "
    xSql = xSql & " AND O_FC請求書2023.[店舗CD] = W_FC管理_店舗単位.[店舗CD] "
	xSql = xSql & "WHERE O_FC請求書2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND (O_FC請求書2023.請求書番号 IN (" & agstrSeikyuNo & "))"
	
'DEBUG用
'Response.Write vbCRLF & "ZeeData<textarea name=""xSql"" cols=""120"" rows=""14"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agZeeData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1006)
		call csOutputLogTxt(err.number, "afGetZeeData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2006)
		exit function
	end select
	
	afGetZeeData = true
	
end function

function afGetKingakuData
'************************************************************************
'*  関数名      : function afGetKingakuData()
'*  版数        : 001
'*  機能概要    : 請求書金額データを取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xTempTbl1()	'一時テーブル
Dim xTempTbl2()	'一時テーブル
Dim xIdx1		'一時INDEX
Dim xIdx2		'一時INDEX
Dim xSabikiKurikosi	'差引繰越金額
Dim xSeikyuGokei	'今回請求額合計
Dim xTempYYYYMM
Dim xStartDay
Dim xEndDay
	
	afGetKingakuData = false
	
	xSql = "SELECT 請求書番号,請求締日,O_FC請求書2023.[FCｵｰﾅｰ企業CD],前回残高,今回請求金額,今回請求消費税額,FC締日,支払期日"
	xSql = xSql & " FROM O_FC請求書2023"
	xSql = xSql & " LEFT JOIN (SELECT [FCｵｰﾅｰ企業CD],締日 AS FC締日 FROM M_FC管理2023 WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & ") AS W_FC管理"
	xSql = xSql & " ON O_FC請求書2023.[FCｵｰﾅｰ企業CD] = W_FC管理.[FCｵｰﾅｰ企業CD]"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND O_FC請求書2023.請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " GROUP BY 請求書番号,請求締日,O_FC請求書2023.[FCｵｰﾅｰ企業CD],前回残高,今回請求金額,今回請求消費税額,FC締日,支払期日"
'DEBUG用
'Response.Write vbCRLF & "Kingaku<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,xTempTbl1,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1007)
		call csOutputLogTxt(err.number, "afGetKingakuData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2007)
		exit function
	case SQL_SUCCESS
		ReDim Preserve agKingakuData(14, UBound(xTempTbl1,2))
		for xIdx2 = 0 to UBound(xTempTbl1,2)
			xTempYYYYMM = Left(xTempTbl1(1,xIdx2),7)
			Call csGetGetudoDate(xTempYYYYMM, xTempTbl1(6,xIdx2), 1, xStartDay, xEndDay)
			xSql = "SELECT IsNull(SUM(入金金額),0),IsNull(SUM(振込手数料),0),IsNull(SUM(調整金額),0) FROM O_入金"
			xSql = xSql & " "
			xSql = xSql & "WHERE 企業CD = " & Session("wk_ComCD")
			xSql = xSql & " AND FCｵｰﾅｰ企業CD=" & xTempTbl1(2,xIdx2)
			xSql = xSql & " AND 入金日付 BETWEEN '" & xStartDay & "' AND '" & xEndDay & "'"
'DEBUG用
'Response.Write vbCRLF & "NyukinKingaku<textarea name=""xSql"" cols=""120"" rows=""3"">" & xSql & "</textarea>"
'Response.End
			
			select case cfMkArraySearchData(xSql,xRecCont,xTempTbl2,False)
			case SQL_NG
			'エラー時の処理
				asHTMLComment(xSql)
				call asDisplayMsg(1008)
				call csOutputLogTxt(err.number, "afGetKingakuData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
				exit function
			case SQL_DATA_NONE
			'データ無し処理
				'asHTMLComment(xSql)
				call asDisplayMsg(2008)
				exit function
			case SQL_SUCCESS
			end select
			'差引繰越金額=前回残高-入金額-調整額
			xSabikiKurikosi = CLng(xTempTbl1(3,xIdx2)) - CLng(xTempTbl2(0,0)) - CLng(xTempTbl2(1,0)) - CLng(xTempTbl2(2,0))
			'今回請求額=差引繰越金額+今回請求金額+今回請求消費税額
			xSeikyuGokei = xSabikiKurikosi + CLng(xTempTbl1(4,xIdx2)) + CLng(xTempTbl1(5,xIdx2))
			
			'agKingakuDataに格納
			agKingakuData(KINGAKU_SEIKYUCD, xIdx2) = xTempTbl1(0,xIdx2)								'請求書番号
			agKingakuData(KINGAKU_SIMEBI, xIdx2) = xTempTbl1(1,xIdx2)								'請求締日
			agKingakuData(KINGAKU_ZEECD, xIdx2) = xTempTbl1(2,xIdx2)								'請求先企業CD
			agKingakuData(KINGAKU_ZENKAI, xIdx2) = xTempTbl1(3,xIdx2)								'前回請求額
			agKingakuData(KINGAKU_NYUKIN, xIdx2) = (CLng(xTempTbl2(0,0)) + CLng(xTempTbl2(1,0)))	'入金額
			agKingakuData(KINGAKU_TESUURYO, xIdx2) = CLng(xTempTbl2(1,0))                           '振込手数料
			agKingakuData(KINGAKU_CHOSEI, xIdx2) = CLng(xTempTbl2(2,0))								'調整額
			agKingakuData(KINGAKU_KONKAI, xIdx2) = xTempTbl1(4,xIdx2)								'今回請求額
			agKingakuData(KINGAKU_KONZEI, xIdx2) = xTempTbl1(5,xIdx2)								'今回請求消費税額
			agKingakuData(KINGAKU_ZENSIMEBI, xIdx2) = xStartDay										'前回締日
			agKingakuData(KINGAKU_FCSIMEBI, xIdx2) = xTempTbl1(6,xIdx2)								'M_FC管理2023.締日
																									'請求締日レポート用文字列
			agKingakuData(KINGAKU_SIMEBIRPT,xIdx2) _
				= "（御請求締日：" & Left(xEndDay,4) & "年" & Mid(xEndDay,6,2) & "月" & Right(xEndDay,2) & "日）"
			agKingakuData(KINGAKU_SABIKI,xIdx2) = xSabikiKurikosi									'差引繰越金額
			agKingakuData(KINGAKU_SEIKYUKEI,xIdx2) = xSeikyuGokei									'今回請求額合計
			
			if CStr(xTempTbl1(7,xIdx2)) = "0" then 
				agKingakuData(KINGAKU_SIHARAIBIRPT,xIdx2) = ""
			else
				agKingakuData(KINGAKU_SIHARAIBIRPT,xIdx2) _
					= "（御支払期日：" & Left(xTempTbl1(7,xIdx2),4) & "年" & Mid(xTempTbl1(7,xIdx2),6,2) & "月" & Right(xTempTbl1(7,xIdx2),2) & "日）"
			end if
		next
	end select
	
	afGetKingakuData = true
	
end function


function afGetGokeiData
'************************************************************************
'*  関数名      : function afGetGokeiData()
'*  版数        : 001
'*  機能概要    : O_FC請求書明細2023から合計データを取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
	afGetGokeiData = False

	xSql = "SELECT 請求書番号,店舗CD,仕入先CD,日付,行番号,請求金額,消費税,明細区分"
	xSql = xSql & " FROM O_FC請求書明細2023"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書明細2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " AND 合計区分 = 1 AND 請求区分=0"
	xSql = xSql & " ORDER BY O_FC請求書明細2023.店舗CD,日付"
	
'DEBUG用
'Response.Write vbCRLF & "仕入消費税<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,agShiireZeiCount,agShiireZeiData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1009)
		call csOutputLogTxt(err.number, "afGetGokeiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		agShiireZeiCount = 0
		'asHTMLComment(xSql)
		'call asDisplayMsg(2009)
		'exit function
	end select
	
	xSql = "SELECT 請求書番号,店舗CD,日付,行番号,請求項目,請求金額,消費税,明細区分"
	xSql = xSql & " FROM O_FC請求書明細2023"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書明細2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " AND 合計区分 = 1 AND 請求区分=1"
	xSql = xSql & " ORDER BY O_FC請求書明細2023.店舗CD,日付"
	
'DEBUG用
'Response.Write vbCRLF & "請求合計<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agSeikyuGokeiData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1010)
		call csOutputLogTxt(err.number, "afGetGokeiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2010)
		exit function
	end select
	
	afGetGokeiData = True
	
end function

function afGetMFcData
'************************************************************************
'*  関数名      : function afGetMFcData()
'*  版数        : 001
'*  機能概要    : 
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
Dim xIdx			'一時INDEX
Dim xSeikyuNo		'請求書番号
Dim xStrZeeKigyoCd  '請求先企業CDのカンマ区切り保持用
Dim xSql
Dim xRecCont        '処理レコード数
	
	afGetMFcData = false

    '請求先企業CDをすべて取得
    for xIdx=0 to UBound(agZeeData,2)
		xStrZeeKigyoCd = xStrZeeKigyoCd & agKingakuData(KINGAKU_ZEECD, xIdx) & ","
	next

    '最終文字のカット
	xStrZeeKigyoCd = left(xStrZeeKigyoCd,len(xStrZeeKigyoCd)-1)

    'M_FC管理2023から必要な情報を取得
    xSql = "SELECT 残高管理区分 ,請求書出力方法 ,請求消費税計算方法 ,仕入分消費税計算単位 ,伝票単位"
    xSql = xSql & " ,合計出力単位_日付 ,合計出力単位_仕入先 ,合計出力単位_店舗"
    xSql = xSql & " ,改頁条件_仕入先 ,改頁条件_店舗 ,改頁条件_最終計"
    xSql = xSql & " ,[2行目以降のヘッダ表示],FCｵｰﾅｰ企業CD"
    xSql = xSql & " ,請求書出力単位"
	xSql = xSql & " FROM M_FC管理2023"
	xSql = xSql & " "
	xSql = xSql & "WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND FCｵｰﾅｰ企業CD IN(" & xStrZeeKigyoCd & ")"

    select case cfMkArraySearchData(xSql,xRecCont,agMFcTbl,False)
	case SQL_NG
	'エラー時の処理
	    asHTMLComment(xSql)
	    call asDisplayMsg(1010)
	    call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
	    exit function
	case SQL_DATA_NONE
	'データ無し処理
	    call asDisplayMsg(2010)
	    exit function
	end select   

	afGetMFcData = true
	
end function

function afCreateWkData
'************************************************************************
'*  関数名      : function afCreateWkData()
'*  版数        : 001
'*  機能概要    : 請求書レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xIdx			'一時INDEX
Dim xSeikyuNo		'請求書番号
Dim xSql 
	
	afCreateWkData = false
	
	Server.ScriptTimeout = 300
	
	for xIdx=0 to UBound(agSeikyuNoList)
		xSeikyuNo = CLng(agSeikyuNoList(xIdx))
		agstrSeikyuYM = agSeikyuYMList(xIdx)	'請求年月		
		agIntHeaderNoneFlg = 0
		agIntMaxGyosuu = MAX_GYOSUU
        agintSeikyusyoKbn = agSeikyusyoKbnList(xIdx)	'請求書区分
		if Not(afCreateWkSeikyuNo(xSeikyuNo)) then
			exit function
		end if
	next
	
	afCreateWkData = true
	
end function


Function afCreateWkSeikyuNo(apSeikyuNo)
'************************************************************************
'*  関数名      : function afCreateWkSeikyuNo()
'*  版数        : 001
'*  機能概要    : 請求書レポート発行用のワーク作成
'*  引数        : apSeikyuNo : 請求書番号
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : Rev 23.11.10 【保守対応】V2A9-974 【FC請求】課金対象仕入先で紐づいていない仕入先が請求書に表示される(help-10498) by tamura
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'*              : Rev 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403） by 戸田
'************************************************************************
Dim apFCZerCd	'請求元企業CD
Dim apFCZeeCd	'FCｵｰﾅｰ企業CD
Dim apSimebi	'請求締日
Dim apYYYYMM	'請求年月
Dim apZenSimebi	'前回締日
Dim apFCShime	'FC締日
Dim xKigyoCd
Dim xTenpoCd	'店舗CD
Dim xTenpoNm	'店舗名称
Dim xShiireCd	'仕入先CD
Dim xShiireNm	'仕入先名称
Dim xHiduke		'日付
Dim xKubun		'区分（伝票区分or明細区分）
Dim xGyoNo		'行番号
Dim xDenpyoNo	'伝票番号
Dim xKoumoku	'項目
Dim xSuuryo		'数量
Dim xTaniNm		'単位名称
Dim xTanka		'単価
Dim xKingaku	'金額
Dim xShohizei	'消費税額
Dim xZeikomi	'税込金額
Dim xGyosuu		'行数
Dim xReturnsYM  '返品元年月
Dim xSeisanYMD  '精算年月日

Dim xSimebiYm   '請求締日一時保持
Dim xEndOfMonth '請求締日一時保持から請求締日の月の末日を取得し格納

Dim xSql				'SQL文
Dim xRecCont			'処理レコード数
Dim xNyukinData()		'入金データテーブル
Dim xTenpoShiireData()	'店舗-仕入先データテーブル
Dim xMeisaiKeyData()	'対象明細のキーと順序データテーブル
Dim xMeisaiData()		'明細データテーブル
Dim xIdx			'一時INDEX
Dim xZeeIdx			'一時INDEX
Dim xKingakuIdx		'一時INDEX
Dim xMeisaiIdx		'一時INDEX
Dim xZerIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xMFcIdx			'一時INDEX
Dim xShiireSimebi	'一時仕入締日
Dim xDate		'一時値
Dim xFlg		'一時値
Dim xStartDay	'一時値
Dim xEndDay		'一時値
Dim xTempFlg	'一時フラグ

Dim xBakMeisaiType	'明細種別バックアップ
Dim xBakHiduke		'日付バックアップ
Dim xBakShiireCd	'仕入先CDバックアップ
Dim xBakShiireNm	'仕入先名称バックアップ
Dim xBakTenpoCd		'店舗CDバックアップ
Dim xBakTenpoNm		'店舗名称バックアップ
Dim xBakKigyoCd		'企業CDバックアップ

Dim xFlgUpdateHiduke	'日付グループ更新
Dim xFlgUpdateShiireCd	'仕入先CDグループ更新
Dim xFlgUpdateTenpoCd	'店舗CDグループ更新
Dim xHeaderline			'一時行数(グループヘッダ用)
Dim xFlgNewLine			'行挿入フラグ
Dim xFlgNewPage			'改頁フラグ
Dim xIntCheck			'グループヘッダ行位置確認
Dim xSyuturyokuTani     '合計出力単位計算用

Dim xTemp()
Dim xTempCnt	
Dim xRoyalTbl()
Dim xTenpoZeiritsubetsuTbl() '店舗毎の税率別の合計データ格納用

Dim xOldTenpo
Dim xOldKigyo
Dim xTempSql

Dim xUriageKbn
Dim xUriageDateFr
Dim xUriageDateTo
Dim xTaisyoM
Dim xTempTbl()
Dim xZandakaManage
Dim xInvoiceOutMethod 
Dim xShiireTaxCalcUnitJudge '仕入分消費税計算単位の計算用
Dim xSeikyuOutputUnit '請求書出力単位


	afCreateWkSeikyuNo = False

	
	'★★★★★★★★★★
	'★xZeeIdxを求める
	For xZeeIdx = 0 to UBound(agZeeData,2)
		If CLng(agZeeData(ZEE_SEIKYUCD,xZeeIdx)) = apSeikyuNo Then
			Exit For
		End If
	Next
	'★★★★★★★★★★
	'★xKingakuIdxを求める
	For xKingakuIdx = 0 to UBound(agKingakuData,2)
		If CLng(agKingakuData(KINGAKU_SEIKYUCD,xKingakuIdx)) = apSeikyuNo Then
			Exit For
		End If
	Next
	'★★★★★★★★★★
	'★xZerIdxを求める
	For xZerIdx = 0 to UBound(agZerData,2)
		If CLng(agZerData(ZER_ZEECD,xZerIdx)) = CLng(agKingakuData(KINGAKU_ZEECD,xKingakuIdx)) Then
			Exit For
		End If
	Next
	'★★★★★★★★★★
	'★請求書固定値を求める
	apFCZerCd = Session("wk_ComCD")
	apFCZeeCd = agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
	apSimebi = agKingakuData(KINGAKU_SIMEBI,xKingakuIdx)
	apYYYYMM = Left(apSimebi,7)
	apZenSimebi = agKingakuData(KINGAKU_ZENSIMEBI,xKingakuIdx)
	apFCShime = CInt(agKingakuData(KINGAKU_FCSIMEBI,xKingakuIdx))

    Call csGetGetudoDate(Left(agKingakuData(KINGAKU_SIMEBI, xKingakuIdx),7), agKingakuData(KINGAKU_FCSIMEBI, xKingakuIdx), 1, xStartDay, xEndDay)              
    apSeikyuShimebi = xEndDay '請求締日

    For xIdx2=0 to UBound(agMFcTbl,2)
        'M_FC管理2023の取得結果の中から、処理対象のFCｼﾞｰ企業CDのレコード（のインデックス）を検索
        If CLng(agMFcTbl(12,xIdx2)) = CLng(apFCZeeCd) Then
            xMFcIdx = xIdx2
            Exit For
        End If
    Next

    '仕入分消費税計算単位を計算する
    '※M_FC管理2023．仕入分消費税計算単位が伝票単位であっても、実際の請求処理で伝票単位で計算されていない場合があるため
    xShiireTaxCalcUnitJudge = afGetShiireTaxCalcUnitJudge(apFCZerCd ,apSeikyuNo)

    xZandakaManage = agMFcTbl(0,xMFcIdx) '残高管理区分
    xInvoiceOutMethod = agMFcTbl(1,xMFcIdx) '請求書出力方法
    apIntSeikyuTaxCalcMethod = agMFcTbl(2,xMFcIdx) '請求消費税計算方法

    If CInt(xShiireTaxCalcUnitJudge) = 1 Then
        '伝票単位での仕入分消費税計算が行われている場合
        '仕入分消費税計算単位
        apIntShiireTaxCalcUnit = 2
    Else
        '伝票単位での仕入分消費税計算が行われていない場合
        '仕入分消費税計算単位
        apIntShiireTaxCalcUnit = 1 
    End If

    agintDenpyoTani = agMFcTbl(4,xMFcIdx) '伝票単位
    agintGokeiHiduke = agMFcTbl(5,xMFcIdx) '合計出力単位_日付
    agintGokeiShiire = agMFcTbl(6,xMFcIdx) '合計出力単位_仕入先
    agintGokeiTenpo = agMFcTbl(7,xMFcIdx) '合計出力単位_店舗
	apintPageSiiresaki = agMFcTbl(8,xMFcIdx) '改頁条件_仕入先
	apintPageTenpo = agMFcTbl(9,xMFcIdx) '改頁条件_店舗
	apintPageSaisyukei = agMFcTbl(10,xMFcIdx) '改頁条件_最終計
    agintHeader = agMFcTbl(11,xMFcIdx)'2行目以降のヘッダ表示 
    xSeikyuOutputUnit = agMFcTbl(13,xMFcIdx) '請求書出力単位

    '店舗CD取得
    '請求書出力単位が店舗単位で請求処理されたものはここで店舗CDが取得でき、それ以外は店舗CDが0となる
    xSql = "SELECT ISNULL(店舗CD, 0)"
	xSql = xSql & " FROM SVO_FC請求書再発行2023"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrHidDateTime & "'"
	xSql = xSql & " AND 出力区分=1"
    xSql = xSql & " AND 請求書番号=" & apSeikyuNo

    Select Case cfGetSearchData(xSql,apTenpoUnitTenpoCd,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1011)
		call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		Exit Function
	End Select		

    If CInt(apTenpoUnitTenpoCd) <> 0 Then
        '店舗単位請求書の場合、内部的には合計出力単位_店舗にチェックが入っているのと同じ
        agintGokeiTenpo = 1 '合計出力単位_店舗

        '売上金額合計ラベル消去用
        apTenpoSeikyuUriageGokeiLabelDelete = 0
    End If 

    
    '出力単位計算用
    Dim xGokeiHiduke
    Dim xGokeiShiire
    Dim xGokeiTenpo
    
    If agintGokeiHiduke = 1 then '合計出力単位_日付
        xGokeiHiduke = 1
    Else 
        xGokeiHiduke = 0
    End If
    If agintGokeiShiire = 1 then'合計出力単位_仕入先
        xGokeiShiire = 2
    Else 
        xGokeiShiire = 0
    End If
    If agintGokeiTenpo = 1 then'合計出力単位_店舗
        xGokeiTenpo = 4
    Else 
        xGokeiTenpo = 0
    End If

    '出力単位
    agSyuturyokuTani = xGokeiHiduke + xGokeiShiire + xGokeiTenpo + (agintDenpyoTani * 8)

    '改頁Key計算用
    Dim xPageTenpo
    Dim xPageSiiresaki
    Dim xPageSaisyukei

    if apintPageTenpo = 1 then
		xPageTenpo = 2
	else
		xPageTenpo = 0
	end if
	if apintPageSiiresaki = 1 then
		xPageSiiresaki = 4
	else
		xPageSiiresaki = 0
	end if
	if apintPageSaisyukei = 1 then
		xPageSaisyukei = 8
	else
		xPageSaisyukei = 0
	end if

    '改頁Key
	agPageKey = xPageTenpo + xPageSiiresaki + xPageSaisyukei

	'ロイヤリティ出力対象か？
	xSql = "SELECT 請求項目"
    xSql = xSql & " ,請求金額 "
    xSql = xSql & " ,消費税 "
	xSql = xSql & " FROM O_FC請求書明細2023 "
    xSql = xSql & " WHERE 企業CD=" & apFCZerCd
	xSql = xSql & " AND 請求書番号=" & apSeikyuNo
	xSql = xSql & " AND 合計区分=1"
	xSql = xSql & " AND 請求項目 like '【ロイヤリティ%'"
	
	Select Case cfMkArraySearchData(xSql,xTempCnt,xRoyalTbl,False)
	case SQL_DATA_NONE
		apintRoyalFlg = 0
	case SQL_SUCCESS
		apintRoyalFlg = 1
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1011)
		call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		Exit Function
	end select		
	
	'ﾛｲﾔﾘﾃｨ出力時→マスタ情報取得
	if apintRoyalFlg = 1 then
		
		'マスタ情報取得
        If CInt(apTenpoUnitTenpoCd) <> 0 Then
            '過去の請求書で、現在店舗単位だが、以前は店舗単位でなかった場合の請求書は、
            'O_FC請求書2023に店舗CDを持っていないため、apTenpoUnitTenpoCdが0でない場合、の条件でここを通らせない

            '店舗単位で実行された請求の場合
            xSql = "SELECT "
            xSql = xSql & " CASE WHEN M_FC管理2023_店舗単位.ﾛｲﾔﾘﾃｨ設定使用区分 = 1 "
            xSql = xSql & "           THEN M_FC管理2023_店舗単位.ﾛｲﾔﾘﾃｨ対象売上 "
            xSql = xSql & "       ELSE M_FC管理2023.ﾛｲﾔﾘﾃｨ対象売上 "
            xSql = xSql & "   END AS ﾛｲﾔﾘﾃｨ対象売上"
            xSql = xSql & " ,CASE WHEN M_FC管理2023_店舗単位.ﾛｲﾔﾘﾃｨ設定使用区分 = 1 "
            xSql = xSql & "           THEN M_FC管理2023_店舗単位.ﾛｲﾔﾘﾃｨ対象月度"
            xSql = xSql & "       ELSE M_FC管理2023.ﾛｲﾔﾘﾃｨ対象月度 "
            xSql = xSql & "   END AS ﾛｲﾔﾘﾃｨ対象月度"
            xSql = xSql & " ,M_FC管理2023.締日 "
            xSql = xSql & " FROM M_FC管理2023"
            xSql = xSql & " LEFT JOIN"
            xSql = xSql & "    (SELECT * FROM M_FC管理2023_店舗単位 "
            xSql = xSql & "     WHERE 店舗CD =" & apTenpoUnitTenpoCd
            xSql = xSql & "    ) AS M_FC管理2023_店舗単位 "
            xSql = xSql & " ON M_FC管理2023_店舗単位.企業CD = M_FC管理2023.企業CD "   
            xSql = xSql & " AND M_FC管理2023_店舗単位.FCｵｰﾅｰ企業CD = M_FC管理2023.FCｵｰﾅｰ企業CD "
		    xSql = xSql & " WHERE M_FC管理2023.企業CD=" & apFCZerCd
		    xSql = xSql & "   AND M_FC管理2023.FCｵｰﾅｰ企業CD=" & apFCZeeCd
        Else
            xSql = "select ﾛｲﾔﾘﾃｨ対象売上,ﾛｲﾔﾘﾃｨ対象月度,締日 from M_FC管理2023 "
		    xSql = xSql & " where 企業CD=" & apFCZerCd
		    xSql = xSql & "   and FCｵｰﾅｰ企業CD=" & apFCZeeCd
        End If
        
		Select Case cfMkArraySearchData(xSql,xTempCnt,xTempTbl,False)
		Case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			Call asDisplayMsg(1020)
			call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			Exit Function
		Case SQL_DATA_NONE
			Call asDisplayMsg(1020)
			Exit Function
		end select	
		
		xUriageKbn = cint(xTempTbl(0,0))

		'売上対象期間取得
		xTaisyoM = left(dateadd("m",-1*cint(xTempTbl(1,0)) ,apYYYYMM & "/01"),7)	
		Call csGetGetudoDate(xTaisyoM, cint(xTempTbl(2,0)), 1, xUriageDateFr, xUriageDateTo)
	
	end if
	
	'★変数初期化
	for xIdx = 0 to 16
		apDenpyoNum(xIdx) = 0
		apKingaku(xIdx) = 0
		apShohizei(xIdx) = 0
		apZeikomi(xIdx) = 0
	next
	xTenpoCd	= 0		'店舗CD
	xTenpoNm	= ""	'店舗名称
	xShiireCd	= 0		'仕入先CD
	xShiireNm	= ""	'仕入先名称
	xHiduke		= ""	'日付
	xKubun		= 0		'区分（伝票区分or明細区分）
	xGyoNo		= 0		'行番号
	xDenpyoNo	= 0		'伝票番号
	xKoumoku	= ""	'項目
	xSuuryo		= 0		'数量
	xTaniNm		= ""	'単位名称
	xTanka		= 0		'単価
	xKingaku	= 0		'金額
	xShohizei	= 0		'消費税額
	xZeikomi	= 0		'税込金額
	xGyosuu		= 1		'表示順
	xBakHiduke = ""
	xBakShiireCd = 0
	xBakShiireNm = ""
	xBakTenpoCd = 0
	xBakTenpoNm = ""
	xBakKigyoCd = 0
	
	apGokeiHidukeNoneFlg = false
	
    If xZandakaManage = 0 Then
        'ヘッダの入金データを無視する
        agKingakuData(KINGAKU_ZENKAI, xKingakuIdx) = "NULL" '前回請求額
        agKingakuData(KINGAKU_NYUKIN, xKingakuIdx) = "NULL" '入金額
        agKingakuData(KINGAKU_TESUURYO, xKingakuIdx) = "NULL" '振込手数料
        agKingakuData(KINGAKU_CHOSEI, xKingakuIdx) = "NULL" '調整額
        agKingakuData(KINGAKU_SABIKI,xKingakuIdx) = "NULL" '差引繰越金額
        
        '今回御請求額 = 今回請求金額 + 今回請求消費税額
        agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx) = CLng(agKingakuData(KINGAKU_KONKAI, xKingakuIdx)) _
                                                        + CLng(agKingakuData(KINGAKU_KONZEI, xKingakuIdx))
    End If

    '★★★★★★★★★★
	'★SQL共通部分
	Call asGetCommonInsertSql(apSeikyuNo,xZeeIdx,xKingakuIdx,xZerIdx)
	'★★★★★★★★★★

    '残高管理=1（する）請求書区分=1:一括の時のみ入金データを取得 
    If xZandakaManage = 1 And CLng(agintSeikyusyoKbn) = 1 Then

	    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	    '☆　　　　　　　　　　　　　入金明細データ　　　　　　　　　　　　　☆
	    '☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	    xSql = "SELECT [FCｵｰﾅｰ企業CD],入金日付,入金金額,振込手数料,調整金額"
	    xSql = xSql & " FROM O_入金"
	    xSql = xSql & " "
	    xSql = xSql & "WHERE O_入金.企業CD = " & apFCZerCd
	    xSql = xSql & " AND [FCｵｰﾅｰ企業CD] = " & apFCZeeCd
	    xSql = xSql & " AND 入金日付 BETWEEN '" & apZenSimebi & "' AND '" & apSimebi & "'"
    'DEBUG用
    'Response.Write vbCRLF & "入金明細データ<textarea name=""xSql"" cols=""120"" rows=""3"">" & xSql & "</textarea>"
    'Response.End
	
	    Select Case cfMkArraySearchData(xSql,xRecCont,xNyukinData,False)
	    Case SQL_NG
	    'エラー時の処理
		    asHTMLComment(xSql)
		    Call asDisplayMsg(1011)
		    call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		    Exit Function
	    Case SQL_DATA_NONE
	    'データ無し処理
		    'asHTMLComment(xSql)
		    'Call asDisplayMsg(2011)
		    'Exit Function
	    Case SQL_SUCCESS
		    For xIdx = 0 To UBound(xNyukinData,2)
			    '日付
			    xHiduke	= xNyukinData(1,xIdx)
			    '入金金額=金額+振込手数料+調整金額
			    xKingaku	= CLng(xNyukinData(2,xIdx)) + CLng(xNyukinData(3,xIdx)) + CLng(xNyukinData(4,xIdx))
                If apIntSeikyuTaxCalcMethod = 1 Then
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
			        apKingaku(KEY_NYUKIN) = apKingaku(KEY_NYUKIN) + xKingaku
                Else
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                    apZeikomi(KEY_NYUKIN) = apZeikomi(KEY_NYUKIN) + xKingaku
                End If

			    xSql = afGetNyukinInsertSql(xHiduke,xKingaku,xGyosuu)
    'DEBUG用
    'Response.Write vbCRLF & "入金データ挿入<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
    'Response.End
			    On Error Resume Next
			    objConn.EXECUTE xSql,xRecCont
			    If err<>0 Then
				    asHTMLComment(xSql)
				    Call asDisplayMsg(1012)
				    Exit Function
			    End If
			    On Error Goto 0
			    xGyosuu = xGyosuu + 1
		    Next
		    '☆☆☆　Satus表示　☆☆☆☆
			    call csSetPGSTATUS_Bar(1)
		    '☆☆☆　Satus表示　☆☆☆☆
		    '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
		    '★　　　　　　　　　　　　　入金合計　　　　　　　　　　　　　　★
		    '★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★★
		    if Not(afInsertGokeiData(0,-1,"",0,"",xGyosuu,"【入金合計】",KEY_NYUKIN,xHiduke)) Then
			    Call asDisplayMsg(1013)
			    Exit Function
		    End If
		
		    If Not(afInsertBlankLine(0,-1,"",0,xGyosuu)) Then
			    Call asDisplayMsg(1015)
			    Exit Function
		    End If
		    '☆☆☆　Satus表示　☆☆☆☆
			    call csSetPGSTATUS_Bar(1)
		    '☆☆☆　Satus表示　☆☆☆☆
	    End Select       
    End If

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆　　　　　　　　　仕入明細データと請求明細データ　　　　　　　　　☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ 対象店舗と仕入先データ取得
    
	'SQL文作成
	xSql = "SELECT W_対象店舗.企業CD,W_対象店舗.店舗CD,TenpoType,M_企業仕入先.仕入先CD,IsNull(締日,0)"
	xSql = xSql & " FROM ("
	xSql = xSql & "  SELECT 企業CD,0 AS TenpoType,店舗CD FROM M_店舗"
    If CInt(apTenpoUnitTenpoCd) <> 0 Then
        'O_FC請求書2023の店舗CDが0ではない場合、店舗単位の請求書と判断
        xSql = xSql & "  WHERE 企業CD=" & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd & " AND 店舗CD = " & apTenpoUnitTenpoCd
    Else
        xSql = xSql & "  WHERE 企業CD=" & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd
    End If
	xSql = xSql & "  UNION"
	xSql = xSql & "  SELECT 企業CD,1 AS TenpoType,店舗CD FROM M_店舗"
    If CInt(apTenpoUnitTenpoCd) <> 0 Then
        'O_FC請求書2023の店舗CDが0ではない場合、店舗単位の請求書と判断
        xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & apFCZerCd & " AND 企業CD = " & apFCZeeCd & " AND 店舗CD = " & apTenpoUnitTenpoCd
    Else
	    xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & apFCZerCd & " AND 企業CD = " & apFCZeeCd
    End If
	xSql = xSql & ") AS W_対象店舗"
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択"
	xSql = xSql & " ON W_対象店舗.企業CD=M_店舗仕入先選択.企業CD AND W_対象店舗.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & " INNER JOIN M_企業仕入先"
	xSql = xSql & " ON W_対象店舗.企業CD=M_企業仕入先.企業CD AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	
	xSql = xSql & " AND M_企業仕入先.仕入先CD NOT IN (SELECT 仕入先CD FROM M_FC課金対象外仕入先2023 WHERE 企業CD= " & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd & ")"
	
'DEBUG用
'Response.Write vbCRLF & "店舗-仕入先データ<textarea name=""xSql"" cols=""120"" rows=""6"">" & xSql & "</textarea>"
'Response.End
	
	Select Case cfMkArraySearchData(xSql,xRecCont,xTenpoShiireData,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1020)
		call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		Exit Function
	Case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		'Call asDisplayMsg(2020)
		'Exit Function
	Case SQL_SUCCESS
		'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
		'@@@@@@@@@@@@@@@@@@@@@@@@@@ 対象明細データの順序とキー取得

        xSql = ""
        '請求書区分：3（仕入分以外のみ）の時、仕入データ取得の処理は通らないようにする
        If CLng(agintSeikyusyoKbn) <> 3 Then
	    '☆S_仕入伝票HF
		    Select Case agintDenpyoTani
		    Case 0,1	'伝票出力単位：明細,伝票
			    xSql = "SELECT 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,S_仕入伝票HF.企業伝票番号 AS PKey2,0 AS PKey3"
		    'DEBUG用
		    '	xSql = "SELECT TOP 1000 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,企業伝票番号 AS PKey2,0 AS PKey3"
		    Case 2	'伝票出力単位：合計のみ
			    xSql = "SELECT 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,S_仕入伝票HF.企業伝票番号 AS PKey2,'' AS PKey3"
		    End Select

		    xSql = xSql & ",S_仕入伝票HF.店舗CD AS 店舗CD,S_仕入伝票HF.仕入先CD AS 仕入先CD,精算仕入日 AS 日付,伝票区分 AS 区分"
		    xSql = xSql & ",店舗名称,仕入先名称"
		    xSql = xSql & ",店舗伝票外税対象金額"
            If apStartReducedTaxRateFlg Then
                xSql = xSql & ",店舗伝票外税消費税金額 + 店舗伝票内税消費税金額 AS 消費税"
                xSql = xSql & ",店舗伝票合計金額 - 店舗伝票内税消費税金額 AS 合計金額"
            Else
                xSql = xSql & ",店舗伝票外税消費税金額 AS 消費税"
                xSql = xSql & ",店舗伝票合計金額 AS 合計金額"
            End If
            xSql = xSql & ",'【伝票計】'as 伝票計"
            If apStartReducedTaxRateFlg Then
                xSql = xSql & ",S_仕入伝票HF.返品元年月 "
                xSql = xSql & ",S_仕入伝票HF.精算仕入日 "
                xSql = xSql & ",NULL AS 消費税率"
            End If      
		    xSql = xSql & "  FROM S_仕入伝票HF"
            If apStartReducedTaxRateFlg Then
                xSql = xSql & " INNER JOIN S_仕入伝票ｻﾌﾞHF"
                xSql = xSql & "    ON S_仕入伝票ｻﾌﾞHF.企業CD       = S_仕入伝票HF.企業CD"
                xSql = xSql & "   AND S_仕入伝票ｻﾌﾞHF.企業伝票番号 = S_仕入伝票HF.企業伝票番号"
            End If
		    xSql = xSql & " INNER JOIN"
		    xSql = xSql & "       (SELECT DISTINCT 対象店舗企業CD"
		    xSql = xSql & "             , 仕入先CD"
		    xSql = xSql & "             , 店舗CD"
		    xSql = xSql & "          FROM O_FC請求書明細2023"
		    xSql = xSql & "         WHERE 企業CD = " & apFCZerCd
		    xSql = xSql & "           AND 請求書番号 = " & apSeikyuNo
		    'xSql = xSql & "           AND 仕入先CD <> 0"
		    xSql = xSql & "       ) WK_FC請求書明細"
		    xSql = xSql & "    ON CASE WHEN WK_FC請求書明細.対象店舗企業CD = 0"
		    xSql = xSql & "            THEN S_仕入伝票HF.企業CD"
		    xSql = xSql & "            ELSE WK_FC請求書明細.対象店舗企業CD"
		    xSql = xSql & "        END = S_仕入伝票HF.企業CD"
		    xSql = xSql & "   AND CASE WHEN WK_FC請求書明細.店舗CD = 99999"
		    xSql = xSql & "            THEN S_仕入伝票HF.店舗CD"
		    xSql = xSql & "            ELSE WK_FC請求書明細.店舗CD"
		    xSql = xSql & "        END = S_仕入伝票HF.店舗CD"
		    xSql = xSql & "   AND CASE WHEN WK_FC請求書明細.仕入先CD = 0"
		    xSql = xSql & "            THEN S_仕入伝票HF.仕入先CD"
		    xSql = xSql & "            ELSE WK_FC請求書明細.仕入先CD"
		    xSql = xSql & "        END = S_仕入伝票HF.仕入先CD"
		    xSql = xSql & "  LEFT JOIN"
		    xSql = xSql & "       M_店舗"
		    xSql = xSql & "    ON M_店舗.企業CD = S_仕入伝票HF.企業CD"
		    xSql = xSql & "   AND M_店舗.店舗CD = S_仕入伝票HF.店舗CD"
		    xSql = xSql & "  LEFT JOIN"
		    xSql = xSql & "       M_仕入先"
		    xSql = xSql & "    ON M_仕入先.仕入先CD = S_仕入伝票HF.仕入先CD"
		    xSql = xSql & " WHERE S_仕入伝票HF.伝票区分 <> 2"
		    xSql = xSql & "   AND S_仕入伝票HF.支払区分 = 0"
		    xTempFlg = False
		    For xIdx = 0 To UBound(xTenpoShiireData,2)
			    xShiireSimebi = CInt(xTenpoShiireData(4, xIdx))
			    If xShiireSimebi <> 0 Then
		    'DEBUG用
		    '	If xShiireSimebi = 0 Then
				    xDate = Left(DateAdd("m", -1, agstrSeikyuYM),7)
				    If xShiireSimebi = 99 Then
					    If apFCShime = 99 Then
						    xDate = agstrSeikyuYM
					    End If
				    Else
					    If xShiireSimebi <= apFCShime Then
						    xFlg = 0
					    Else
						    xFlg = 1
					    End If
				    End If
				    Call csGetGetudoDate(xDate, xShiireSimebi, xFlg, xStartDay, xEndDay)
				    If xTempFlg Then
					    xSql = xSql & " OR "
				    Else
					    xSql = xSql & " AND ("
					    xTempFlg = True
				    End If
				    xSql = xSql & "(S_仕入伝票HF.企業CD=" & xTenpoShiireData(0, xIdx)
				    xSql = xSql & " AND S_仕入伝票HF.店舗CD=" & xTenpoShiireData(1, xIdx)
				    xSql = xSql & " AND S_仕入伝票HF.仕入先CD=" & xTenpoShiireData(3, xIdx)
				    xSql = xSql & " AND 精算仕入日 BETWEEN '" & xStartDay & "' AND '" & xEndDay & "')"
			    End If
		    Next
		    If xTempFlg Then
			    xSql = xSql & ")"
		    End If
	    '☆UNION
		    xSql = xSql & " UNION "
		
		    '仕入データが一件もなかった場合
		    if xTempFlg = False then
			    xSql = ""
		    end if
        End If


	    '☆O_FC請求書明細2023
		Select Case agintDenpyoTani
		Case 0,1	'伝票出力単位：明細,伝票
			xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細2023.対象店舗企業CD AS PKey1,請求書番号 AS PKey2,行番号 AS PKey3"
			xSql = xSql & ",O_FC請求書明細2023.店舗CD AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
			xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			xSql = xSql & ",請求金額,消費税,0 AS 伝票計"
            If apStartReducedTaxRateFlg Then
                xSql = xSql & ",請求項目"
                xSql = xSql & ",'' AS 返品元年月"
                xSql = xSql & ",'' AS 精算年月日"
                xSql = xSql & ",CASE WHEN ISNULL(O_FC請求書明細2023.税率区分, 0) = 0 THEN 0"
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 1 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新消費税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 2 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      ELSE 0"
                xSql = xSql & " END AS 消費税率"
            Else
                xSql = xSql & ",請求項目"
            End If 
            
		Case 2	'伝票出力単位：合計のみ
			'xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細2023.企業CD AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
			Select Case agSyuturyokuTani Mod 8
			Case 0,2	'日付合計:OFF	店舗合計:OFF
				xSql = xSql & "SELECT 2 AS MeisaiType,99999999 AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
				xSql = xSql & ",99999 AS 店舗CD,999999999 AS 仕入先CD,'' AS 日付,明細区分 AS 区分"
				xSql = xSql & ",'' AS 店舗名称,'' AS 仕入先名称"
			Case 1,3	'日付合計:ON	店舗合計:OFF
				xSql = xSql & "SELECT 2 AS MeisaiType,99999999 AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
				xSql = xSql & ",99999 AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
				xSql = xSql & ",'' AS 店舗名称,'' AS 仕入先名称"
			Case 4,6	'日付合計:OFF	店舗合計:ON
				xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細2023.対象店舗企業CD AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
				xSql = xSql & ",O_FC請求書明細2023.店舗CD AS 店舗CD,999999999 AS 仕入先CD,'' AS 日付,明細区分 AS 区分"
				xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			Case 5,7	'日付合計:ON	店舗合計:ON
				xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細2023.対象店舗企業CD AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
				xSql = xSql & ",O_FC請求書明細2023.店舗CD AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
				xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			End Select
			xSql = xSql & ",SUM(請求金額) AS 請求金額,SUM(消費税) AS 消費税,0 AS 伝票計"
            If apStartReducedTaxRateFlg Then
                xSql = xSql & ",請求項目"
                xSql = xSql & ",'' AS 返品元年月"
                xSql = xSql & ",'' AS 精算年月日"
                xSql = xSql & ",CASE WHEN ISNULL(O_FC請求書明細2023.税率区分, 0) = 0 THEN 0"
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 1 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新消費税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 2 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      ELSE 0"
                xSql = xSql & " END AS 消費税率"
            Else
                xSql = xSql & ",請求項目"
            End If

            xSyuturyokuTani = agSyuturyokuTani Mod 8
            If CLng(agintSeikyusyoKbn) = 3 And agintDenpyoTani = 2 And _
             (xSyuturyokuTani = 1 Or xSyuturyokuTani = 3) Then
                '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみかつ合計出力単位_店舗がOFFの場合、
                'ORDER BYで順番を制御するための列を追加
                xSql = xSql & ",CASE WHEN MIN(O_FC請求書明細2023.店舗CD) = 99999 THEN 1"
                xSql = xSql & " ELSE 2"
                xSql = xSql & " END AS 店舗CDSort"
            End If
            
		End Select
		xSql = xSql & " FROM O_FC請求書明細2023"
        xSql = xSql & " INNER JOIN M_ｺﾝﾄﾛｰﾙ"
        xSql = xSql & " ON M_ｺﾝﾄﾛｰﾙ.ID = 1"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.店舗CD=(CASE WHEN O_FC請求書明細2023.店舗CD>9999 THEN 0 ELSE O_FC請求書明細2023.店舗CD END)"
		xSql = xSql & " WHERE O_FC請求書明細2023.企業CD=" & apFCZerCd
		
		xOldKigyo = 0
		xOldTenpo = 0
		For xIdx = 0 To UBound(xTenpoShiireData,2)
			if ccur(xOldKigyo) <> ccur(xTenpoShiireData(0, xIdx)) or _
				ccur(xOldTenpo) <> ccur(xTenpoShiireData(1, xIdx)) then
			
				If xIdx = 0 Then
					xSql = xSql & " AND ("
				Else
					xSql = xSql & " OR "
				End If
				xSql = xSql & "(M_店舗.企業CD=" & xTenpoShiireData(0, xIdx)
				xSql = xSql & " AND M_店舗.店舗CD=" & xTenpoShiireData(1, xIdx) & ")"

				xOldKigyo = xTenpoShiireData(0, xIdx)
				xOldTenpo = xTenpoShiireData(1, xIdx)
				
			end if				
			If xIdx = UBound(xTenpoShiireData,2) Then
			    xSql = xSql & " OR (O_FC請求書明細2023.店舗CD>9999))"
		    End If
		Next

		xSql = xSql & " AND 請求書番号=" & apSeikyuNo
		xSql = xSql & " AND 合計区分=0 AND 請求区分=1"
		If agintDenpyoTani = 2 Then
			Select Case agSyuturyokuTani Mod 8
			Case 0,2	'日付合計:OFF	店舗合計:OFF
				xSql = xSql & " GROUP BY 請求書番号,請求項目,明細区分"
			Case 1,3	'日付合計:ON	店舗合計:OFF
				xSql = xSql & " GROUP BY 請求書番号,請求項目,明細区分,日付"
			Case 4,6	'日付合計:OFF	店舗合計:ON
				xSql = xSql & " GROUP BY O_FC請求書明細2023.対象店舗企業CD,請求書番号,請求項目,明細区分,O_FC請求書明細2023.店舗CD,店舗名称"
			Case 5,7	'日付合計:ON	店舗合計:ON
				xSql = xSql & " GROUP BY O_FC請求書明細2023.対象店舗企業CD,請求書番号,請求項目,明細区分,O_FC請求書明細2023.店舗CD,店舗名称,日付"
			End Select
            If apStartReducedTaxRateFlg Then
                xSql = xSql & ",CASE WHEN ISNULL(O_FC請求書明細2023.税率区分, 0) = 0 THEN 0"
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 1 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新消費税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      WHEN O_FC請求書明細2023.税率区分 = 2 THEN CASE WHEN O_FC請求書明細2023.日付 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日"
                xSql = xSql & "                                                      THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率 ELSE M_ｺﾝﾄﾛｰﾙ.旧軽減税率"
                xSql = xSql & "                                                                             END "
                xSql = xSql & "      ELSE 0"
                xSql = xSql & " END"
            End If
		End If
		
		'ﾛｲﾔﾘﾃｨ出力時時
		if apintRoyalFlg = 1 then
			'仕入、請求で取得されなかった店舗を追加
             
			xTempSql = xTempSql & " union"
			xTempSql = xTempSql & " select 3 as MeisaiType,Tbl_対象店舗.企業CD as PKey1,0 as PKey2," 
			if agintDenpyoTani = 2 then
				xTempSql = xTempSql & "'' as PKey3,"
			else
				xTempSql = xTempSql & "0 as PKey3,"
			end if				
			xTempSql = xTempSql & " Tbl_対象店舗.店舗CD,99999999 as 仕入先CD,'9999/99/99' as 日付,0 as 区分,Tbl_対象店舗.店舗名称 as 店舗名称,'' as 仕入先名称,0,0,0,''"
            If apStartReducedTaxRateFlg Then
                xTempSql = xTempSql & " ,'','',''"
            End If
            
            xSyuturyokuTani = agSyuturyokuTani Mod 8
            If CLng(agintSeikyusyoKbn) = 3 And agintDenpyoTani = 2 And _
             (xSyuturyokuTani = 1 Or xSyuturyokuTani = 3) Then
                '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみかつ合計出力単位_店舗がOFFの場合、
                'ORDER BYで順番を制御するための列を追加
                xTempSql = xTempSql & ", 2 AS 店舗CDSort"
            End If

			xTempSql = xTempSql & " FROM ("
			xTempSql = xTempSql & "  SELECT 企業CD,0 AS TenpoType,店舗CD,店舗名称 FROM M_店舗"
			xTempSql = xTempSql & "  WHERE 企業CD=" & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd
            If CInt(apTenpoUnitTenpoCd) <> 0 Then
                xTempSql = xTempSql & " AND 店舗CD = " & apTenpoUnitTenpoCd
            End If
			xTempSql = xTempSql & "  UNION"
			xTempSql = xTempSql & "  SELECT 企業CD,1 AS TenpoType,店舗CD,店舗名称 FROM M_店舗"
			xTempSql = xTempSql & "  WHERE FCｻﾞｰ企業CD=" & apFCZerCd & " AND 企業CD = " & apFCZeeCd
            If CInt(apTenpoUnitTenpoCd) <> 0 Then
                xTempSql = xTempSql & " AND 店舗CD = " & apTenpoUnitTenpoCd
            End If
			xTempSql = xTempSql & ") AS Tbl_対象店舗"  
           
            If CLng(agintSeikyusyoKbn) = 3 And agintDenpyoTani = 2 And _
             (xSyuturyokuTani = 0 Or xSyuturyokuTani = 2 Or xSyuturyokuTani = 1 Or xSyuturyokuTani = 3) Then
                '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみかつ合計出力単位_店舗がOFFの場合、
                '請求で取得されなかった店舗を検索するため取得済みの店舗を取得する必要があるため、取得用SQLを作成
                '（請求明細で取得された店舗を除き、不正レコードを出力させないため）
                Dim xGetTenpoSql
                xGetTenpoSql =  afGetSeikyuTenpoSql(apFCZerCd,apSeikyuNo)

                xTempSql = xTempSql & " left join (select distinct PKey1,店舗CD from (" & xGetTenpoSql & ") WTBL_取得店舗 ) WTBL_取得店舗"
            Else
                xTempSql = xTempSql & " left join (select distinct PKey1,店舗CD from (" & xSql & ") WTBL_取得店舗 ) WTBL_取得店舗"
            End If

			xTempSql = xTempSql & "   on  Tbl_対象店舗.企業CD = WTBL_取得店舗.PKey1 "
			xTempSql = xTempSql & "   and Tbl_対象店舗.店舗CD = WTBL_取得店舗.店舗CD "
			if xUriageKbn = 0 then
				xTempSql = xTempSql & " left join (select 企業CD,店舗CD,sum(総売上) as 売上 from A_日別売上F "
			else
				xTempSql = xTempSql & " left join (select 企業CD,店舗CD,sum(純売上) as 売上 from A_日別売上F "
			end if
			xTempSql = xTempSql & "     where 売上日 between '" & xUriageDateFr & "' and '" & xUriageDateTo & "' "
			xTempSql = xTempSql & "     group by 企業CD,店舗CD) A_日別売上F "
			xTempSql = xTempSql & "   on  Tbl_対象店舗.企業CD = A_日別売上F.企業CD "
			xTempSql = xTempSql & "   and Tbl_対象店舗.店舗CD = A_日別売上F.店舗CD "
			xTempSql = xTempSql & " where WTBL_取得店舗.店舗CD is null "
			xTempSql = xTempSql & "   and A_日別売上F.売上 is not null "

			xSql = xSql & xTempSql	
		end if
		
	'☆ORDER BY
		Select Case agSyuturyokuTani Mod 8
		Case 0	'日付合計:OFF	仕入先合計:OFF	店舗合計:OFF
			xSql = xSql & " ORDER BY MeisaiType,日付,PKey2"
		Case 1	'日付合計:ON	仕入先合計:OFF	店舗合計:OFF
			xSql = xSql & " ORDER BY 日付,MeisaiType,PKey2"
            If CLng(agintSeikyusyoKbn) = 3 And agintDenpyoTani = 2 Then
                '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみ
                xSql = xSql & " ,店舗CDSort"
            End If
		Case 2	'日付合計:OFF	仕入先合計:ON	店舗合計:OFF
			xSql = xSql & " ORDER BY 仕入先CD,MeisaiType,日付,PKey2"
		Case 3	'日付合計:ON	仕入先合計:ON	店舗合計:OFF
			xSql = xSql & " ORDER BY 仕入先CD,日付,MeisaiType,PKey2"
            If CLng(agintSeikyusyoKbn) = 3 And agintDenpyoTani = 2 Then
                '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみ
                xSql = xSql & " ,店舗CDSort"
            End If
		Case 4	'日付合計:OFF	仕入先合計:OFF	店舗合計:ON
			xSql = xSql & " ORDER BY 店舗CD,MeisaiType,日付,PKey2"
		Case 5	'日付合計:ON	仕入先合計:OFF	店舗合計:ON
			xSql = xSql & " ORDER BY 店舗CD,日付,MeisaiType,PKey2"
		Case 6	'日付合計:OFF	仕入先合計:ON	店舗合計:ON
			xSql = xSql & " ORDER BY 店舗CD,仕入先CD,MeisaiType,日付,PKey2"
		Case 7	'日付合計:ON	仕入先合計:ON	店舗合計:ON
			xSql = xSql & " ORDER BY 店舗CD,仕入先CD,日付,MeisaiType,PKey2"
		End Select
'DEBUG用
'Response.Write vbCRLF & "対象明細データ<textarea name=""xSql"" cols=""120"" rows=""20"">" & xSql & "</textarea>"
'Response.End
		Select Case cfMkArraySearchData(xSql,xRecCont,xMeisaiKeyData,False)
		Case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			Call asDisplayMsg(1021)
			call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			'asHTMLComment(xSql)
			'Call asDisplayMsg(2021)
			'Exit Function
		Case SQL_SUCCESS
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(2)
			'☆☆☆　Satus表示　☆☆☆☆
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 明細データの挿入
			
			Dim gyoTyosei '1回だけ処理を行うためのﾌﾗｸﾞ
			gyoTyosei = 0
			
			For xIdx = 0 To UBound(xMeisaiKeyData,2)
						
				'入金ﾃﾞｰﾀ有時で入金ﾃﾞｰﾀの次の場合は行数調整をしない。
				'合計出力単位：店舗ﾁｪｯｸ無、仕入先ﾁｪｯｸ有
				'改頁条件：入金ﾁｪｯｸ、最終計ﾁｪｯｸ
				'時、調整用
				if gyoTyosei = 0 then
				'1回目だけこの処理を行う。
				'売上金額のヘッダー表示分のため (ただし、合計出力単位の店舗にチェックがなく、
				'売上金額のヘッダー表示する場合((店舗ﾁｪｯｸ無 かつ 最終計にﾁｪｯｸ有 かつ ﾛｲﾔﾘﾃｨ出力ﾌﾗｸﾞON) または (店舗ﾁｪｯｸ無 かつ ﾛｲﾔﾘﾃｨ出力ﾌﾗｸﾞON)
					if (agintGokeiTenpo = 0 and apintPageSaisyukei = 0 and apintRoyalFlg = 1) or (agintGokeiTenpo = 0 and apintRoyalFlg = 1) then
						xGyosuu = xGyosuu + 1
						gyoTyosei = 1
					end if
				end if
								
				select case CInt(xMeisaiKeyData(0, xIdx))
				case 1 '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
					'仕入データ
					xKigyoCd = xMeisaiKeyData(1, xIdx)	'企業CD
					xDenpyoNo = CLng(xMeisaiKeyData(2, xIdx))	'企業伝票番号
					xTenpoCd = CLng(xMeisaiKeyData(4, xIdx))	'店舗CD
					xShiireCd = CLng(xMeisaiKeyData(5, xIdx))	'仕入先CD
					xHiduke = xMeisaiKeyData(6, xIdx)			'精算仕入日
					xKubun = CInt(xMeisaiKeyData(7, xIdx))		'伝票区分
					xTenpoNm = xMeisaiKeyData(8, xIdx)			'店舗名称
					xShiireNm = xMeisaiKeyData(9, xIdx)			'仕入先名称
					'xMeisaiKeyData(10, xIdx)	'店舗伝票外税対象金額
					'xMeisaiKeyData(11, xIdx)	'店舗伝票外税消費税金額
					'xMeisaiKeyData(12, xIdx)	'店舗伝票合計金額
					'xMeisaiKeyData(13, xIdx)	'【伝票計】
                    If apStartReducedTaxRateFlg Then
                        xReturnsYM = xMeisaiKeyData(14, xIdx)   '返品元年月
                        xSeisanYMD = xMeisaiKeyData(15, xIdx)   '精算年月日
                    End If

					'合計行等判定
					xFlgUpdateHiduke = False
					xFlgUpdateShiireCd = False
					xFlgUpdateTenpoCd = False
					xFlgNewPage = False
					xHeaderline = 0
					If xBakTenpoCd <> xTenpoCd Then
						If agintGokeiTenpo = 1 Then
							If xIdx <> 0 Then
								xFlgUpdateTenpoCd = True
								If agintGokeiShiire = 1 Then
									xFlgUpdateShiireCd = True
								End If
								If agintGokeiHiduke = 1 Then
									xFlgUpdateHiduke = True
								End If
							End If
							If apintPageTenpo = 1 Then
								xFlgNewPage = True
							End If
							xHeaderline = xHeaderline + 1 + apintRoyalFlg '店舗ヘッダの行数加算
						End If
					End If
					If xBakShiireCd <> xShiireCd Then
						If agintGokeiShiire = 1 Then
							If xIdx <> 0 AND xBakShiireCd <> 0 Then
								xFlgUpdateShiireCd = True
								If agintGokeiHiduke = 1 Then
									xFlgUpdateHiduke = True
								End If
							End If
							If apintPageSiiresaki = 1 Then
								xFlgNewPage = True
							End If
							xHeaderline = xHeaderline + 1	'仕入先ヘッダの行数加算
						End If
					Else
						If xBakTenpoCd <> xTenpoCd Then
							If agintGokeiTenpo = 1 AND agintGokeiShiire = 1 Then
								xHeaderline = xHeaderline + 1 	'仕入先ヘッダの行数加算
							End If
						End If
					End If
					If xBakHiduke <> xHiduke Then
						If agintGokeiHiduke = 1 Then
							If xIdx <> 0 Then
								xFlgUpdateHiduke = True
							End If
						End If
					End If
					If xFlgUpdateHiduke Then
						If xBakMeisaiType = 1 Then
							'日付仕入計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
								Call asDisplayMsg(1030)
								Exit Function
							End If
						Else
							'日付請求計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
								Call asDisplayMsg(1030)
								Exit Function
							End If
							'日付計挿入
'							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
'									xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
'								Call asDisplayMsg(1030)
'								Exit Function
'							End If
						End If
					End If
					If xFlgUpdateShiireCd Then
						'仕入先計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
							Call asDisplayMsg(1031)
							Exit Function
						End If
					End If
					If xFlgUpdateTenpoCd Then
						If xBakMeisaiType = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1032)
								Exit Function
							End If
                            
                            '請求書区分：2（仕入分のみ）かつ仕入分消費税計算単位が2:伝票単位
                            If CLng(agintSeikyusyoKbn) = 2 And CLng(apIntShiireTaxCalcUnit) = 2 Then
                                '店舗毎の税率別の合計を取得
                                xSql = "SELECT 店舗CD"
						        xSql = xSql & " ,SUM(標準税率対象金額) AS 標準税率対象金額"
                                xSql = xSql & " ,SUM(軽減税率対象金額) AS 軽減税率対象金額"
                                xSql = xSql & " ,SUM(非課税対象金額) AS 非課税対象金額"
                                xSql = xSql & " FROM O_FC請求書明細2023"
                                xSql = xSql & " WHERE 企業CD = " & apFCZerCd
                                xSql = xSql & " AND 請求書番号 = " & apSeikyuNo
                                xSql = xSql & " AND 合計区分 = 1"
                                xSql = xSql & " AND 請求区分 = 0"
                                xSql = xSql & " AND 店舗CD = " & xBakTenpoCd
                                xSql = xSql & " GROUP BY 店舗CD"

                                Select Case cfMkArraySearchData(xSql,xRecCont,xTenpoZeiritsubetsuTbl,False)
		                        Case SQL_NG
		                        'エラー時の処理
			                        asHTMLComment(xSql)
			                        Call asDisplayMsg(1021)
			                        call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			                        Exit Function
		                        Case SQL_DATA_NONE
		                        'データ無し処理 なし
		                        Case SQL_SUCCESS
                                    '店舗10%対象合計挿入
                                    If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOHYOUJUN)) then
								        Call asDisplayMsg(1032)
								        Exit Function
							        End If
                                    '店舗8%対象合計挿入
                                    If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOKEIGEN)) then
								        Call asDisplayMsg(1032)
								        Exit Function
							        End If
                                    '店舗非課税対象合計挿入
                                    If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOHIKAZEI)) then
								        Call asDisplayMsg(1032)
								        Exit Function
							        End If
                                End Select
                            End If
                            
						ElseIf agintGokeiShiire = 0 AND agintGokeiHiduke = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1032)
								Exit Function
							End If
						End If
                        '請求書区分：2（仕入分のみ）の場合は店舗請求合計は挿入しない
                        If CLng(agintSeikyusyoKbn) <> 2 Then
						    '店舗請求合計挿入
						    If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								    xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
							    Call asDisplayMsg(1032)
							    Exit Function
						    End If
                        End If
						'店舗計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
							Call asDisplayMsg(1032)
							Exit Function
						End If
					End If
					'改頁
					If xFlgNewPage Then
						If Not(afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
							Call asDisplayMsg(1033)
							Exit Function
						End If
					End If

					'行位置確認
					If xHeaderline > 0 Then
						xIntCheck = (xGyosuu + xHeaderline) Mod agIntMaxGyosuu
						If xIntCheck >= 1 AND xIntCheck <= xHeaderline Then
							Call afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)
						End If
						'ヘッダ行数加算
						xGyosuu = xGyosuu + xHeaderline
					End If
					
					'バックアップ
					xBakHiduke = xHiduke
					xBakShiireCd = xShiireCd
					xBakShiireNm = xShiireNm
					xBakTenpoCd = xTenpoCd
					xBakTenpoNm = xTenpoNm
					xBakKigyoCd = xKigyoCd
					
					Select Case agintDenpyoTani
					Case 0	'伝票出力単位：明細
                        xSql = "INSERT INTO SVO_FC請求書発行2023 "
						xSql = xSql & " (SESSIONID,作成日時,請求書番号,請求元郵便番号,請求元住所１"
						xSql = xSql & ",請求元住所２,請求元電話番号,請求元FAX番号,請求元名称,振込先銀行,振込先支店"
						xSql = xSql & ",項目太字ﾌﾗｸﾞ1,項目太字ﾌﾗｸﾞ2,項目太字ﾌﾗｸﾞ3,項目入力ﾌﾗｸﾞ"
						xSql = xSql & ",振込口座,請求先郵便番号,請求先住所１,請求先住所２,請求先電話番号,請求先FAX番号"
						xSql = xSql & ",請求先名称,請求締日,請求先企業CD,前回請求額,入金額,振込手数料,調整額,差引繰越金額,今回請求額"
						xSql = xSql & ",今回請求消費税額,今回請求額合計,店舗CD,店舗名称,仕入先CD,仕入先名称,伝票番号"
						xSql = xSql & ",日付,行番号,項目,数量,単価単位,単価,税抜金額,税込金額,消費税,伝票枚数,表示順,種別"
						xSql = xSql & ",改頁Key,企業CD,企業食材CD,業者食材CD,売上金額,ﾛｲﾔﾘﾃｨ出力区分,支払期日 "
                        If apStartReducedTaxRateFlg Then
                            xSql = xSql & ",返品元年月 ,仕入日, 消費税率 , 伝票補足 "
                        End If
                        xSql = xSql & ",適格請求書発行事業者登録番号,請求消費税計算方法,ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分,印影画像ﾌｧｲﾙﾊﾟｽ "
                        xSql = xSql & ") "
						xSql = xSql & " SELECT '" & CStr(Session.SessionID) & "','" & agstrSystemDate & "'," & apSeikyuNo
						xSql = xSql & ",'" & agZerData(ZER_YUUBIN,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_SHOZAI1,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_SHOZAI2,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_TEL,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_FAX,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_MEISHOU,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_GINKOU,xZerIdx) & "'"
						xSql = xSql & ",'" & agZerData(ZER_SITEN,xZerIdx) & "'"
						xSql = xSql & "," & Cint(agZerData(ZER_BOLDFLG1,xZerIdx))
						xSql = xSql & "," & Cint(agZerData(ZER_BOLDFLG2,xZerIdx))
						xSql = xSql & "," & Cint(agZerData(ZER_BOLDFLG3,xZerIdx))
						xSql = xSql & "," & Cint(agZerData(ZER_INPUTFLG,xZerIdx))
						if agZerData(ZER_SYUBETU,xZerIdx) = "0" then
							xSql = xSql & ",'（普通）" & agZerData(ZER_KOUZA,xZerIdx) & "'"
						elseif agZerData(ZER_SYUBETU,xZerIdx) = "1" then
							xSql = xSql & ",'（当座）" & agZerData(ZER_KOUZA,xZerIdx) & "'"
						else
							xSql = xSql & ",'" & agZerData(ZER_KOUZA,xZerIdx) & "'"
						end if
						xSql = xSql & ",'" & agZeeData(ZEE_YUUBIN,xZeeIdx) & "'"
						xSql = xSql & ",'" & agZeeData(ZEE_SHOZAI1,xZeeIdx) & "'"
						xSql = xSql & ",'" & agZeeData(ZEE_SHOZAI2,xZeeIdx) & "'"
						xSql = xSql & ",'" & agZeeData(ZEE_TEL,xZeeIdx) & "'"
						xSql = xSql & ",'" & agZeeData(ZEE_FAX,xZeeIdx) & "'"
						xSql = xSql & ",'" & agZeeData(ZEE_MEISHOU,xZeeIdx) & "'"
						xSql = xSql & ",'" & agKingakuData(KINGAKU_SIMEBIRPT,xKingakuIdx) & "'"
						xSql = xSql & "," & agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_ZENKAI,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_NYUKIN,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_TESUURYO,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_CHOSEI,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_SABIKI,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_KONKAI,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_KONZEI,xKingakuIdx)
						xSql = xSql & "," & agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx)
						xSql = xSql & "," & xTenpoCd			'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"		'店舗名称
						xSql = xSql & "," & xShiireCd			'仕入先CD
						xSql = xSql & ",'" & xShiireNm & "'"	'仕入先名称
						xSql = xSql & "," & xDenpyoNo			'企業伝票番号
						xSql = xSql & ",'" & xBakHiduke & "'"	'精算仕入日
						xSql = xSql & ",行番号"
						xSql = xSql & ",''"
                        If xKubun = 1 Then
						    xSql = xSql & ",  -1 * 仕入数量"
                        Else
						    xSql = xSql & ", 仕入数量"
                        End If
						xSql = xSql & ",''"
                        If apStartReducedTaxRateFlg Then                          
                            If apIntSeikyuTaxCalcMethod = 1 Then
                                'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
						        xSql = xSql & ",店舗税抜単価" '単価
                            Else
                                'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                                xSql = xSql & ",店舗税抜単価 + 店舗単価消費税" '単価
                            End If

                            '新消費税計算方法開始前：内税の場合、明細単位で税抜金額を求めても伝票合計と誤差が出るので、税抜金額は非表示。
                            '新消費税計算方法開始後：税抜積上げの場合、表示。税込積上げの場合、非表示。
                            If xKubun = 1 Then
                                xSql = xSql & ", -1 * "
                            Else
                                xSql = xSql & ","
                            End If
                            If apIntSeikyuTaxCalcMethod = 1 Then
                                'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                                '税抜金額
                                xSql = xSql & " CASE WHEN 新消費税計算方法開始ﾌﾗｸﾞ = 0 "
                                xSql = xSql & "      THEN CASE WHEN 消費税区分 = 1 "
                                xSql = xSql & "                THEN NULL "
                                xSql = xSql & "                ELSE 店舗仕入金額 "
                                xSql = xSql & "           END "
                                xSql = xSql & "      ELSE CASE WHEN 消費税区分 = 1 "
                                xSql = xSql & "                THEN dbo.fn_金額計算_整数端数処理(店舗税抜単価 * 仕入数量,合計端数桁数,合計端数処理区分) "
                                xSql = xSql & "                ELSE 店舗仕入金額 "
                                xSql = xSql & "           END "
                                xSql = xSql & " END "
                            Else
                                'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                                '税抜金額
                                xSql = xSql & " NULL"
                            End If
                        Else
						    xSql = xSql & ",店舗仕入単価"
                            If xKubun = 1 Then
						        xSql = xSql & ", -1 *  店舗仕入金額"
                            Else
						        xSql = xSql & ",       店舗仕入金額"
                            End If
                        End If
                        If apIntSeikyuTaxCalcMethod = 2 Then
                            'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                            '税込金額
                            xSql = xSql & ",dbo.fn_金額計算_整数端数処理((店舗税抜単価 + 店舗単価消費税) * 仕入数量, 合計端数桁数, 合計端数処理区分)" '税込金額
                        Else
                            'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                            '税込金額
                            xSql = xSql & ",NULL"
                        End If

						xSql = xSql & ",0"						'消費税
						xSql = xSql & ",0"						'伝票枚数
                        If apStartReducedTaxRateFlg Then
						    xSql = xSql & ",行番号+" & (xGyosuu)	'軽減税率対応後帳票の場合は伝票ヘッダがあるため行数が増える
                        Else
                            xSql = xSql & ",行番号+" & (xGyosuu-1)	'軽減税率対応前帳票の場合
                        End If
						xSql = xSql & ",0"						'レコード種別（0:明細行）
						xSql = xSql & "," & MAX_GYOSUU			'改頁KEY
						xSql = xSql & "," & xMeisaiKeyData(1, xIdx)	'仕入伝票企業CD
						xSql = xSql & ",企業食材CD"					'企業食材CD
						xSql = xSql & ",業者食材CD"					'業者食材CD
						xSql = xSql & ",0,0"                        '売上金額,ﾛｲﾔﾘﾃｨ出力区分
						xSql = xSql & ",'" & agKingakuData(KINGAKU_SIHARAIBIRPT,xKingakuIdx) & "'"
                        If apStartReducedTaxRateFlg Then
                            xSql = xSql & ",'" & xReturnsYM & "'"       '返品元年月
                            xSql = xSql & ",'" & xSeisanYMD & "'"       '精算年月日
                            xSql = xSql & ",消費税率,伝票補足"
                        End If

                        '請求締日がM_ｺﾝﾄﾛｰﾙ．適格請求書開始日以降ならワークテーブルに適格請求書発行事業者登録番号を登録
                        If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then 
                            xSql = xSql & ",'" & agZerData(ZER_INVOICENUMBER,xZerIdx) & "'" '適格請求書発行事業者登録番号
                        Else
                            xSql = xSql & ",''"
                        End If                  
                        
                        xSql = xSql & "," & apIntSeikyuTaxCalcMethod	'請求消費税計算方法
                        
                        'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分登録判定
                        Select Case CLng(agintSeikyusyoKbn) '請求書区分
                            Case 1 '一括
                                If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then
                                '請求締日が適格請求書開始日以降の場合
                                    If agZerData(ZER_INVOICENUMBER,xZerIdx) = "" Then
                                    '適格請求書発行事業者登録番号が取得できない場合
                                        xSql = xSql & ",1" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 1:不可メッセージ
                                    Else 
                                        xSql = xSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
                                    End If
                                Else
                                '請求締日が適格請求書開始日より前の場合
                                    xSql = xSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
                                End If

                            Case 2 '仕入分のみ
                                If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then
                                    If agZerData(ZER_INVOICENUMBER,xZerIdx) = "" Then
                                    '適格請求書発行事業者登録番号が取得できない場合
                                        xSql = xSql & ",1" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 1:不可メッセージ
                                    Else                  
                                        If CLng(apIntShiireTaxCalcUnit) = 1 Then '仕入分消費税計算単位が1:請求単位の場合                       
                                            xSql = xSql & ",2" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 2:仕入分消費税計算単位が請求のメッセージ
                                        Else  '仕入分消費税計算単位が2:伝票単位の場合
                                            xSql = xSql & ",3" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 3:仕入分消費税計算単位が伝票のメッセージ
                                        End If  
                                    End If
                                Else
                                    '請求締日が適格請求書開始日より前の場合
                                    xSql = xSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
                                End If
                        End Select

                        xSql = xSql & " ,'" & afGetSealImpressionPath & "'" 

						xSql = xSql & " FROM "
						xSql = xSql & "(SELECT HF.企業CD, "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.仕入数量     END AS 仕入数量 , "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.企業食材CD   END AS 企業食材CD , "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.業者食材CD   END AS 業者食材CD , "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.店舗仕入単価 END AS 店舗仕入単価 , "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.店舗税抜単価 END AS 店舗税抜単価 , "
                        xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.店舗単価消費税 END AS 店舗単価消費税 , "
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.店舗仕入金額 END AS 店舗仕入金額 ,"
						xSql = xSql & "        CASE WHEN wk_伝票ヘッダ.行番号 = 0 THEN NULL ELSE MF.消費税区分   END AS 消費税区分 "
                        If apStartReducedTaxRateFlg Then
                            xSql = xSql & ",CASE WHEN MF.消費税区分 = 2 "
                            xSql = xSql & "      THEN 0 "
                            xSql = xSql & "      WHEN MF.消費税率区分 = 0 AND HF.精算仕入日 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日 "
                            xSql = xSql & "      THEN M_ｺﾝﾄﾛｰﾙ.新軽減税率 "
                            xSql = xSql & "      WHEN MF.消費税率区分 = 0 "
                            xSql = xSql & "      THEN M_ｺﾝﾄﾛｰﾙ.旧軽減税率 "
                            xSql = xSql & "      WHEN MF.消費税率区分 = 1 AND HF.精算仕入日 >= M_ｺﾝﾄﾛｰﾙ.新消費税開始日 "
                            xSql = xSql & "      THEN M_ｺﾝﾄﾛｰﾙ.新消費税率 "
                            xSql = xSql & "      ELSE M_ｺﾝﾄﾛｰﾙ.旧消費税率 "
                            xSql = xSql & " END AS 消費税率 "
                            xSql = xSql & ",CASE WHEN HF.精算仕入日 >= M_企業仕入先.計算列_新消費税計算方法開始日 THEN 1 ELSE 0 END AS 新消費税計算方法開始ﾌﾗｸﾞ "
                            xSql = xSql & ",M_企業仕入先.消費税計算方法区分 "
                        End If
                        xSql = xSql & ",ISNULL(wk_伝票ヘッダ.行番号, MF.行番号) AS 行番号 "
                        xSql = xSql & ",CASE WHEN wk_伝票ヘッダ.行番号 IS NULL "
                        xSql = xSql & "      THEN NULL "
                        xSql = xSql & "      ELSE   '年月日：' + HF.精算仕入日 + ' 伝票番号：' + CONVERT(VARCHAR, HF.企業伝票番号) "
                        xSql = xSql & "           + CASE WHEN HF.伝票区分   = 1 THEN ' （返品 '   + HF.返品元年月 + '分）'     ELSE '' END "
                        xSql = xSql & "           + CASE WHEN HF.旧税率ﾌﾗｸﾞ = 1 THEN ' （旧税率 ' + HF.仕入日     + '納品分）' ELSE '' END "
                        xSql = xSql & " END AS 伝票補足 "
                        xSql = xSql & " ,M_企業仕入先.合計端数桁数 "
                        xSql = xSql & " ,M_企業仕入先.合計端数処理区分 "
						xSql = xSql & " FROM S_仕入伝票HF AS HF "
                        xSql = xSql & "INNER JOIN S_仕入伝票MF AS MF "
                        xSql = xSql & "   ON MF.企業CD = HF.企業CD "
                        xSql = xSql & "  AND MF.企業伝票番号 = HF.企業伝票番号 "
                        xSql = xSql & "INNER JOIN M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
                        xSql = xSql & "   ON M_ｺﾝﾄﾛｰﾙ.ID = 1 "
                        xSql = xSql & "INNER JOIN M_企業仕入先 WITH(NOLOCK) "
                        xSql = xSql & "   ON M_企業仕入先.企業CD   = HF.企業CD "
                        xSql = xSql & "  AND M_企業仕入先.仕入先CD = HF.仕入先CD "
                        xSql = xSql & "LEFT JOIN ( "    
                        xSql = xSql & "     SELECT NULL AS 行番号"
                        If apStartReducedTaxRateFlg Then
                            '出力単位：明細 のとき、伝票単位に伝票ヘッダを挿入
                            '行番号 = 1 の明細に対して伝票ヘッダと、ダミーのレコードを紐づけることで伝票ヘッダを挿入する
                            xSql = xSql & "     UNION "
                            xSql = xSql & "     SELECT 0 AS 行番号 "
                        End If
                        xSql = xSql & ") AS wk_伝票ヘッダ "
                        xSql = xSql & "  ON MF.行番号 = 1 "              
						xSql = xSql & " WHERE HF.企業CD=" & xMeisaiKeyData(1, xIdx)
						xSql = xSql & " AND HF.企業伝票番号=" & xMeisaiKeyData(2, xIdx)
						xSql = xSql & ") AS S_仕入伝票MF"
'DEBUG用
'Response.Write vbCRLF & "仕入明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							Call asDisplayMsg(1035)
							call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
							Exit Function
						End If
						On Error Goto 0						
						xGyosuu = xGyosuu + xRecCont
						
						apGokeiHidukeNoneFlg = false
										
						If agintGokeiDenpyo = 1 Then
							'伝票計挿入
							xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'店舗伝票外税対象金額
							xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'店舗伝票外税消費税金額
							xZeikomi = CLng(xMeisaiKeyData(12, xIdx))	'店舗伝票合計金額
							Call asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)
							xKoumoku = "【伝票計】"
							If Not(afInsertGokeiData(xKigyoCd,xTenpoCd,xTenpoNm,xShiireCd,xShiireNm, _
									xGyosuu,xKoumoku,KEY_DENPYO,xBakHiduke)) Then
								Call asDisplayMsg(1037)
								Exit Function
							End If
						End If
					Case 1	'伝票出力単位：伝票
						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'店舗伝票外税対象金額
						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'店舗伝票外税消費税金額
						xZeikomi = CLng(xMeisaiKeyData(12, xIdx))	'店舗伝票合計金額
						Call asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)

						xKingaku = apKingaku(KEY_DENPYO)
						xShohizei = apShohizei(KEY_DENPYO)
						xZeikomi = apZeikomi(KEY_DENPYO)
						If xKubun <> 2 Then
							'消費税調整以外
							apDenpyoNum(IRE_HIDUKE) = apDenpyoNum(IRE_HIDUKE) + 1
							apDenpyoNum(KEY_SHIIRE) = apDenpyoNum(KEY_SHIIRE) + 1
							apDenpyoNum(IRE_TENPO) = apDenpyoNum(IRE_TENPO) + 1
							apDenpyoNum(KEY_KIGYO) = apDenpyoNum(KEY_KIGYO) + 1
						End If
						xSql = apCommonSql
						xSql = xSql & "," & xTenpoCd		'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"	'店舗名称
						xSql = xSql & "," & xShiireCd		'仕入先CD
						xSql = xSql & ",'" & xShiireNm & "'"	'仕入先名称
						xSql = xSql & "," & xDenpyoNo			'企業伝票番号
						If Right(xHiduke, 2) = "99" Then
							xSql = xSql & ",''"				'精算仕入日
						Else
							xSql = xSql & ",'" & xHiduke & "'"	'精算仕入日
						End If
						xSql = xSql & "," & xGyoNo			'行番号
						xSql = xSql & ",''"					'項目
						xSql = xSql & ",0"					'数量
						xSql = xSql & ",''"					'単位名称
						xSql = xSql & ",0"					'単価
                        If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                            '請求消費税計算方法が1:税抜金額の積み上げ の場合
                            If CLng(apIntShiireTaxCalcUnit) = 2 Then 
                                '仕入分消費税計算単位が2:伝票単位の場合                       
                                xSql = xSql & "," & xKingaku		'店舗伝票外税対象金額
						        xSql = xSql & "," & xZeikomi        '店舗伝票合計金額
						        xSql = xSql & "," & xShohizei 		'店舗伝票外税消費税金額
                            Else  
                                '仕入分消費税計算単位が1:請求単位の場合
                                xSql = xSql & "," & xKingaku		'店舗伝票外税対象金額
						        xSql = xSql & ",0"                  
						        xSql = xSql & ",0"  		        '店舗伝票外税消費税金額
                            End If
                        Else
                            '請求消費税計算方法が2:税込金額の積み上げ の場合
                            If CLng(apIntShiireTaxCalcUnit) = 2 Then 
                                '仕入分消費税計算単位が2:伝票単位の場合                       
                                xSql = xSql & "," & xKingaku		'店舗伝票外税対象金額
						        xSql = xSql & "," & xZeikomi        '店舗伝票合計金額
						        xSql = xSql & "," & xShohizei 		'店舗伝票外税消費税金額
                            Else  
                                '仕入分消費税計算単位が1:請求単位の場合
                                xSql = xSql & ",0"              	
						        xSql = xSql & "," & xZeikomi        '店舗伝票合計金額
						        xSql = xSql & ",0"          		'店舗伝票外税消費税金額
                            End If
                        End If

						xSql = xSql & ",0"					'伝票枚数
						xSql = xSql & "," & xGyosuu			'表示順
						xSql = xSql & ",0"					'レコード種別（0:明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & "," & xMeisaiKeyData(1, xIdx)
						xSql = xSql & ",''"
						xSql = xSql & ",''"
                        If apStartReducedTaxRateFlg Then
                            xSql = xSql & ",NULL" '消費税率
                        End If
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "仕入伝票データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							Call asDisplayMsg(1039)
							call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
							Exit Function
						End If
						On Error Goto 0
						xGyosuu = xGyosuu + 1
						
						apGokeiHidukeNoneFlg = false
						
					Case 2	'伝票出力単位：合計のみ
						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'店舗伝票外税対象金額
						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'店舗伝票外税消費税金額
						xZeikomi = CLng(xMeisaiKeyData(12, xIdx))	'店舗伝票合計金額
						Call asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)

						If xKubun <> 2 Then
							'消費税調整以外
							apDenpyoNum(IRE_HIDUKE) = apDenpyoNum(IRE_HIDUKE) + 1
							apDenpyoNum(KEY_SHIIRE) = apDenpyoNum(KEY_SHIIRE) + 1
							apDenpyoNum(IRE_TENPO) = apDenpyoNum(IRE_TENPO) + 1
							apDenpyoNum(KEY_KIGYO) = apDenpyoNum(KEY_KIGYO) + 1
						End If
						'金額・枚数積み上げのみ
					End Select
										
				case 2,3 '■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■■
					'請求データ
					xKigyoCd = xMeisaiKeyData(1, xIdx)	'企業CD
					'xMeisaiKeyData(2, xIdx)	'請求書番号
					Select Case agintDenpyoTani
					Case 0,1	'伝票出力単位：明細,伝票
						xGyoNo = xMeisaiKeyData(3, xIdx)			'行番号
					Case 2	'伝票出力単位：合計のみ
						xKoumoku = xMeisaiKeyData(3, xIdx)			'請求項目
					End Select
					xTenpoCd = CLng(xMeisaiKeyData(4, xIdx))	'店舗CD
					xHiduke = xMeisaiKeyData(6, xIdx)			'日付
					xKubun = CInt(xMeisaiKeyData(7, xIdx))		'明細区分
					xTenpoNm = xMeisaiKeyData(8, xIdx)			'店舗名称
					'xMeisaiKeyData(10, xIdx)	'請求金額 or SUM(請求金額)
					'xMeisaiKeyData(11, xIdx)	'消費税 or SUM(消費税)
					'xMeisaiKeyData(13, xIdx)	'請求項目
					'特殊データチェック
					If xTenpoCd = 99999 Then
						xTenpoCd = 0
					End If
					If agintGokeiTenpo = 0 Then
						xTenpoCd = 0
					End If
					'合計行等判定
					xFlgUpdateHiduke = False
					xFlgUpdateShiireCd = False
					xFlgUpdateTenpoCd = False
					xFlgNewPage = False
					xFlgNewLine = False
					xHeaderline = 0
					If xBakTenpoCd <> xTenpoCd Then
						If agintGokeiTenpo = 1 Then
							If xIdx <> 0 Then
								xFlgUpdateTenpoCd = True
								If agintGokeiShiire = 1 Then
									xFlgUpdateShiireCd = True
								End If
								If agintGokeiHiduke = 1 Then
									xFlgUpdateHiduke = True
								End If
							End If
							If apintPageTenpo = 1 Then
								xFlgNewPage = True
							End If
							If xTenpoCd = 0 Then
								xFlgNewLine = True
								xHeaderline = xHeaderline +  apintRoyalFlg
							Else
								xHeaderline = xHeaderline + 1 + apintRoyalFlg	'店舗ヘッダの行数加算
							End If
						End If
					End If
					If xBakShiireCd <> 0 Then
						If agintGokeiShiire = 1 Then
							If xIdx <> 0 AND xBakShiireCd <> 0 Then
								xFlgUpdateShiireCd = True
								If agintGokeiHiduke = 1 Then
									xFlgUpdateHiduke = True
								End If
							End If
							xFlgNewLine = True
							If apintPageSiiresaki = 1 Then
								xFlgNewPage = True
							End If
						End If
					End If
					If xBakHiduke <> xHiduke Then
						If agintGokeiHiduke = 1 Then
							If xIdx <> 0 Then
								xFlgUpdateHiduke = True
							End If
						End If
					End If
					If agintGokeiHiduke = 1 Then
						If xBakMeisaiType = 1 Then
							'日付仕入計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
								Call asDisplayMsg(1050)
								Exit Function
							End If
						End If
					End If
					If xFlgUpdateHiduke Then
						If xBakMeisaiType <> 1 Then
							'日付請求計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
								Call asDisplayMsg(1050)
								Exit Function
							End If
						End If
						'日付計挿入
'						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
'								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
'							Call asDisplayMsg(1050)
'							Exit Function
'						End If
					End If
					If xFlgUpdateShiireCd Then
						'仕入先計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
							Call asDisplayMsg(1051)
							Exit Function
						End If
					End If
					If xFlgUpdateTenpoCd Then
						If xBakMeisaiType = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1052)
								Exit Function
							End If
						End If
						'店舗請求合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
							Call asDisplayMsg(1052)
							Exit Function
						End If
						'店舗計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
							Call asDisplayMsg(1052)
							Exit Function
						End If
					Else
						If xBakMeisaiType = 1 AND agintGokeiTenpo = 1 Then
							If agintGokeiShiire = 1 or agintGokeiHiduke = 0 Then
								'店舗仕入合計挿入
								If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
										xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
									Call asDisplayMsg(1052)
									Exit Function
								End If
							End If
						End If
					End If
					If xFlgNewPage Then
						'改頁
						If Not(afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
							Call asDisplayMsg(1053)
							Exit Function
						End If
					ElseIf xFlgNewLine Then
						Call afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,"",xBakShiireCd,xGyosuu)
					End If

					'行位置確認
					If xHeaderline > 0 Then
						xIntCheck = (xGyosuu + xHeaderline) Mod agIntMaxGyosuu
						If xIntCheck >= 1 AND xIntCheck <= xHeaderline Then
							Call afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)
						End If
						'ヘッダ行数加算
						xGyosuu = xGyosuu + xHeaderline
					End If
					
					'バックアップ
					xBakHiduke = xHiduke
					xBakShiireCd = 0
					xBakShiireNm = ""
					xBakTenpoCd = xTenpoCd
					xBakTenpoNm = xTenpoNm
					xBakKigyoCd = xKigyoCd
					
					Select Case agintDenpyoTani
					Case 0,1	'伝票出力単位：明細,伝票
						xKoumoku = xMeisaiKeyData(13, xIdx)			'請求項目
						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'請求金額
						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'消費税
						'金額、消費税積み上げ
						Call asGetSeikyuShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei)
						If xKubun = 1 Or xKubun = 3 Then	'値引 or 控除
							xShohizei = 0
							xZeikomi = xKingaku
						Else
							xZeikomi = xKingaku + xShohizei
						End If
						xSql = apCommonSql
						xSql = xSql & "," & xTenpoCd		'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"	'店舗名称
						xSql = xSql & ",0"					'仕入先CD
						xSql = xSql & ",''"					'仕入先名称
						xSql = xSql & ",-1"					'伝票番号
						If Right(xHiduke, 2) = "99" Then
                            'MeisaiTypeが3（個別請求データが無いが売上がある店舗）の場合
                            If CInt(xMeisaiKeyData(0, xIdx)) = 3 Then
                                xSql = xSql & ",''"
                            Else
                                '請求年月の月末日を取得し、日付としてINSERT
                                xSimebiYm = CDate(LEFT(agKingakuData(KINGAKU_SIMEBI, xKingakuIdx),7))
                                xEndOfMonth = DateSerial(Year(xSimebiYm), Month(xSimebiYm) + 1, 0) 
                                xSql = xSql & ",'" & xEndOfMonth & "'"		'日付
                            End If
						Else
							xSql = xSql & ",'" & xHiduke & "'"		'日付
						End If
						xSql = xSql & "," & xGyoNo			'行番号
						xSql = xSql & ",'" & xKoumoku & "'"	'請求項目
						xSql = xSql & ",-1"					'仕入数量
						xSql = xSql & ",''"					'単価単位名称

                        '個別請求データの消費税は出力しない
                        xSql = xSql & ",NULL"		        '消費税
                        
                        If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                            '請求消費税計算方法が1:税抜金額の積み上げ の場合
                            xSql = xSql & "," & xKingaku	'税抜金額
                            xSql = xSql & ",0"              '税込金額
                        Else
                            '請求消費税計算方法が2:税込金額の積み上げ の場合
                            xSql = xSql & ",0"          	'税抜金額
                            xSql = xSql & "," & xZeikomi    '税込金額
                        End If				
                        '個別請求データの消費税は出力しない
						xSql = xSql & ",0"		            '消費税
						xSql = xSql & ",0"					'伝票枚数
						xSql = xSql & "," & xGyosuu			'表示順
						xSql = xSql & ",3"					'レコード種別（3:請求明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & "," & xMeisaiKeyData(1, xIdx)
						xSql = xSql & ",''"
						xSql = xSql & ",''"
                        If apStartReducedTaxRateFlg Then
                            'MeisaiTypeが3（個別請求データが無いが売上がある店舗）の場合
                            If CInt(xMeisaiKeyData(0, xIdx)) = 3 Then
                                xSql = xSql & ",NULL"    '消費税率
                            Else
                                xSql = xSql & "," & xMeisaiKeyData(16, xIdx)    '消費税率
                            End If
                        End If
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "請求明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							call asDisplayMsg(1055)
							call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
							exit function
						End If
						On Error Goto 0
						xGyosuu = xGyosuu + 1
					Case 2	'伝票出力単位：合計のみ
						xKoumoku = xMeisaiKeyData(13, xIdx)			'請求項目
						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'SUM(請求金額)
						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'SUM(消費税)
						'金額、消費税積み上げ
						Call asGetSeikyuShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei)
						If xKubun = 1 Or xKubun = 3 Then	'値引 or 控除
							'値引
							xShohizei = 0
							xZeikomi = xKingaku
						Else
						    xZeikomi = xKingaku + xShohizei
						End If
						xSql = apCommonSql
						xSql = xSql & "," & xTenpoCd		'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"	'店舗名称
						xSql = xSql & ",0"					'仕入先CD
						xSql = xSql & ",''"					'仕入先名称
						xSql = xSql & ",-1"					'伝票番号
						If Right(xHiduke, 2) = "99" Then
                            'MeisaiTypeが3（個別請求データが無いが売上がある店舗）の場合
                            If CInt(xMeisaiKeyData(0, xIdx)) = 3 Then
                                xSql = xSql & ",''"
                            Else
                                '請求年月の月末日を取得し、日付としてINSERT
                                xSimebiYm = CDate(LEFT(agKingakuData(KINGAKU_SIMEBI, xKingakuIdx),7))
                                xEndOfMonth = DateSerial(Year(xSimebiYm), Month(xSimebiYm) + 1, 0) 
                                xSql = xSql & ",'" & xEndOfMonth & "'"		'日付
                            End If
						Else
							xSql = xSql & ",'" & xHiduke & "'"	'日付
						End If
						xSql = xSql & ",0"					'行番号
						xSql = xSql & ",'" & xKoumoku & "'"	'請求項目
						xSql = xSql & ",-1"					'仕入数量
						xSql = xSql & ",''"					'単価単位名称

                        '個別請求データの消費税は出力しない
                        xSql = xSql & ",NULL"		        '消費税
                      
                        If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                            '請求消費税計算方法が1:税抜金額の積み上げ の場合
                            xSql = xSql & "," & xKingaku	'税抜金額
                            xSql = xSql & ",0"              '税込金額
                        Else
                            '請求消費税計算方法が2:税込金額の積み上げ の場合
                            xSql = xSql & ",0"          	'税抜金額
                            xSql = xSql & "," & xZeikomi    '税込金額
                        End If				

                        '個別請求データの消費税は出力しない
						xSql = xSql & ",0"          		'消費税
						xSql = xSql & ",0"					'伝票枚数
						xSql = xSql & "," & xGyosuu			'表示順
						xSql = xSql & ",8"					'レコード種別（8:合計のみ：請求明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & "," & xMeisaiKeyData(1, xIdx)
						xSql = xSql & ",''"
						xSql = xSql & ",''"
                        If apStartReducedTaxRateFlg Then
                            'MeisaiTypeが3（個別請求データが無いが売上がある店舗）の場合
                            If CInt(xMeisaiKeyData(0, xIdx)) = 3 Then
                                xSql = xSql & ",NULL"    '消費税率
                            Else
                                xSql = xSql & "," & xMeisaiKeyData(16, xIdx)    '消費税率
                            End If
                        End If
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "請求明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							call asDisplayMsg(1057)
							call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
							exit function
						End If
						On Error Goto 0
						xGyosuu = xGyosuu + 1
					End Select

			    end select
				'バックアップ
				xBakMeisaiType = CInt(xMeisaiKeyData(0, xIdx))

			Next
            
            'ロイヤリティ出力対象の場合
            If apintRoyalFlg = 1 then
                If CInt(apTenpoUnitTenpoCd) <> 0 Then
                    '店舗単位請求書の場合
                    xTenpoCd = CInt(apTenpoUnitTenpoCd)	'店舗CD
                Else
                    '企業単位請求書の場合
                    xTenpoCd = 0	'店舗CD
                End If

                '請求年月の月末日を取得
                xSimebiYm = CDate(LEFT(agKingakuData(KINGAKU_SIMEBI, xKingakuIdx),7))
                xEndOfMonth = DateSerial(Year(xSimebiYm), Month(xSimebiYm) + 1, 0) 

                '99日とすることで、月単位の個別請求と同じ扱いにする
				xHiduke = Replace(CStr(xEndOfMonth),Right(CStr(xEndOfMonth), 2),"99")    '請求計で使用する日付

				xTenpoNm = Null			'店舗名称

    			'合計行等判定
				xFlgUpdateHiduke = False
				xFlgUpdateShiireCd = False
				xFlgUpdateTenpoCd = False
				xFlgNewPage = False
				xFlgNewLine = False
				xHeaderline = 0
				If xBakTenpoCd <> xTenpoCd Then
					If agintGokeiTenpo = 1 Then
						If xIdx <> 0 Then
							xFlgUpdateTenpoCd = True
							If agintGokeiShiire = 1 Then
								xFlgUpdateShiireCd = True
							End If
							If agintGokeiHiduke = 1 Then
								xFlgUpdateHiduke = True
							End If
						End If
						If apintPageTenpo = 1 Then
							xFlgNewPage = True
						End If
						If xTenpoCd = 0 Then
							xFlgNewLine = True
							xHeaderline = xHeaderline +  apintRoyalFlg
						Else
							xHeaderline = xHeaderline + 1 + apintRoyalFlg	'店舗ヘッダの行数加算
						End If
					End If
				End If
				If xBakShiireCd <> 0 Then
					If agintGokeiShiire = 1 Then
						If xIdx <> 0 AND xBakShiireCd <> 0 Then
							xFlgUpdateShiireCd = True
							If agintGokeiHiduke = 1 Then
								xFlgUpdateHiduke = True
							End If
						End If
						xFlgNewLine = True
						If apintPageSiiresaki = 1 Then
							xFlgNewPage = True
						End If
					End If
				End If
				If xBakHiduke <> xHiduke Then
					If agintGokeiHiduke = 1 Then
						If xIdx <> 0 Then
							xFlgUpdateHiduke = True
						End If
					End If
				End If
				If agintGokeiHiduke = 1 Then
					If xBakMeisaiType = 1 Then
						'日付仕入計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
							Call asDisplayMsg(1050)
							Exit Function
						End If
					End If
				End If
				If xFlgUpdateHiduke Then
					If xBakMeisaiType <> 1 Then
						'日付請求計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
							Call asDisplayMsg(1050)
							Exit Function
						End If
					End If
				End If
				If xFlgUpdateShiireCd Then
					'仕入先計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
						Call asDisplayMsg(1051)
						Exit Function
					End If
				End If
				If xFlgUpdateTenpoCd Then
					If xBakMeisaiType = 1 Then
						'店舗仕入合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
							Call asDisplayMsg(1052)
							Exit Function
						End If
					End If
					'店舗請求合計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
						Call asDisplayMsg(1052)
						Exit Function
					End If
					'店舗計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
						Call asDisplayMsg(1052)
						Exit Function
					End If
				Else
					If xBakMeisaiType = 1 AND agintGokeiTenpo = 1 Then
						If agintGokeiShiire = 1 or agintGokeiHiduke = 0 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1052)
								Exit Function
							End If
						End If
					End If
				End If
				If xFlgNewPage Then
					'改頁
					If Not(afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
						Call asDisplayMsg(1053)
						Exit Function
					End If
				ElseIf xFlgNewLine Then
					Call afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,"",xBakShiireCd,xGyosuu)
				End If

				'行位置確認
				If xHeaderline > 0 Then
					xIntCheck = (xGyosuu + xHeaderline) Mod agIntMaxGyosuu
					If xIntCheck >= 1 AND xIntCheck <= xHeaderline Then
						Call afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)
					End If
					'ヘッダ行数加算
					xGyosuu = xGyosuu + xHeaderline
				End If
				
				'バックアップ
				xBakHiduke = xHiduke
				xBakShiireCd = 0
				xBakShiireNm = ""
				xBakTenpoCd = xTenpoCd
				xBakTenpoNm = xTenpoNm
				xBakKigyoCd = xKigyoCd

                'O_FC請求書明細2023からは取得できないロイヤリティの明細をロイヤリティ合計のデータを基に生成
                For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		            If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			            If left(agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx),7) = "【ロイヤリティ" Then
                            xKingaku = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))  '請求金額
				            Exit For
			            End If
		            End If
	            Next	
                
                xKoumoku = "ロイヤリティ"			'請求項目
			    xShohizei = 0	                    '消費税
            
			    '金額、消費税積み上げ
			    Call asGetSeikyuShohizeiDenpyo(xZeeIdx,0,xKingaku,xShohizei)
            
			    xSql = apCommonSql
 
                If CInt(apTenpoUnitTenpoCd) <> 0 Then
                    '店舗単位請求書の場合
                    xSql = xSql & "," & CInt(apTenpoUnitTenpoCd)	'店舗CD
                Else
                    '企業単位請求書の場合
                    xSql = xSql & ",0"		            '店舗CD
                End If
                
			    xSql = xSql & ",''"           	    '店舗名称
			    xSql = xSql & ",0"			        '仕入先CD
			    xSql = xSql & ",''"					'仕入先名称
			    xSql = xSql & ",-1"					'伝票番号

                '請求年月の月末日
                xSql = xSql & ",'" & xEndOfMonth & "'"		'日付

			    xSql = xSql & "," & xGyoNo			'行番号
			    xSql = xSql & ",'" & xKoumoku & "'"	'請求項目
			    xSql = xSql & ",-1"					'仕入数量
			    xSql = xSql & ",''"					'単価単位名称
            
                '個別請求データの消費税は出力しない
                xSql = xSql & ",NULL"		        '消費税
            
                If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                    '請求消費税計算方法が1:税抜金額の積み上げ の場合
                    xSql = xSql & "," & xKingaku	'税抜金額
                    xSql = xSql & ",0"              '税込金額
                Else
                    '請求消費税計算方法が2:税込金額の積み上げ の場合
                    xSql = xSql & ",0"          	'税抜金額
                    xSql = xSql & "," & xKingaku    '税込金額（ロイヤリティの場合、O_FC請求書明細2023.請求金額でOK）
                End If				
                '個別請求データの消費税は出力しない
			    xSql = xSql & ",0"		            '消費税
			    xSql = xSql & ",0"					'伝票枚数
			    xSql = xSql & "," & xGyosuu			'表示順
			    xSql = xSql & ",3"					'レコード種別（3:請求明細行）
			    xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
			    xSql = xSql & ",0"                  '企業CD
			    xSql = xSql & ",''"
			    xSql = xSql & ",''"
                xSql = xSql & "," & apstrStandardTaxRate   '消費税率
			    xSql = xSql & ")"
            
			    On Error Resume Next
			    objConn.EXECUTE xSql,xRecCont
			    If err<>0 Then
				    asHTMLComment(xSql)
				    call asDisplayMsg(1055)
				    call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
				    exit function
			    End If
			    On Error Goto 0
			    xGyosuu = xGyosuu + 1
            End If

			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(3)
			'☆☆☆　Satus表示　☆☆☆☆
			
			'明細表示の場合に、項目と単価単位をデータ格納
			If agintDenpyoTani=0 Then

				xSql = "UPDATE SVO_FC請求書発行2023 SET 項目=(SELECT 企業食材名称 FROM M_企業食材"
				xSql = xSql & " WHERE M_企業食材.企業CD=SVO_FC請求書発行2023.企業CD"
				xSql = xSql & " AND M_企業食材.企業食材CD=SVO_FC請求書発行2023.企業食材CD"
				xSql = xSql & ")"
				xSql = xSql & ",単価単位=(SELECT 単位名称 FROM M_単位"
				xSql = xSql & " WHERE M_単位.単位CD=(SELECT 単価単位 FROM M_業者企業食材"
				xSql = xSql & " WHERE M_業者企業食材.企業CD=SVO_FC請求書発行2023.企業CD"
				xSql = xSql & " AND M_業者企業食材.業者食材CD=SVO_FC請求書発行2023.業者食材CD"
				xSql = xSql & " AND M_業者企業食材.業者CD=SVO_FC請求書発行2023.仕入先CD)"
				xSql = xSql & ")"
                
				xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
				xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
				xSql = xSql & " AND 請求書番号=" & apSeikyuNo
				xSql = xSql & " AND 種別=0"
'DEBUG用
'Response.Write vbCRLF & "項目更新<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					call asDisplayMsg(1058)
					call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
					exit function
				End If
				On Error Goto 0
			End If
			'合計に合わせて更新
			If agintGokeiTenpo = 0 Then
				If agintGokeiShiire = 0 Then
					xSql = "UPDATE SVO_FC請求書発行2023 "
                    xSql = xSql & "  SET 店舗CD=0,仕入先CD=0"
					xBakShiireCd = 0
					xBakTenpoCd = 0
				Else
					xSql = "UPDATE SVO_FC請求書発行2023 "
                    xSql = xSql & " SET 店舗CD=0"
					xBakTenpoCd = 0
				End If
			Else
				If agintGokeiShiire = 0 Then
					xSql = "UPDATE SVO_FC請求書発行2023 "
					xSql = xSql & "  SET 仕入先CD=0"
					xBakShiireCd = 0
				Else
					xSql = ""
				End If
			End If
			If xSql <> "" Then
				xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
				xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
				xSql = xSql & " AND 請求書番号=" & apSeikyuNo
				xSql = xSql & " AND 店舗CD<>-1"
'DEBUG用
'Response.Write vbCRLF & "項目更新<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					call asDisplayMsg(1059)
					call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
					exit function
				End If
				On Error Goto 0
			End If
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆
			'合計行等判定
			xFlgNewPage = False
			If agintGokeiHiduke = 1 Then
				If xBakMeisaiType = 1 Then
					'日付仕入計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
						Call asDisplayMsg(1060)
						Exit Function
					End If
				Else
					'日付請求計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
						Call asDisplayMsg(1060)
						Exit Function
					End If
				End If
				' 日付計挿入
				If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
						xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
					Call asDisplayMsg(1060)
					Exit Function
				End If
			End If
			If agintGokeiShiire = 1 Then
				If xBakShiireCd <> 0 Then
					'仕入先計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
						Call asDisplayMsg(1061)
						Exit Function
					End If
				End If
			End If
			If agintGokeiTenpo = 1 Then
				If xBakMeisaiType = 1 Then
					'店舗仕入合計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
						Call asDisplayMsg(1062)
						Exit Function
					End If
                    
                    '請求書区分：2（仕入分のみ）かつ仕入分消費税計算単位が2:伝票単位
                    If CLng(agintSeikyusyoKbn) = 2 And CLng(apIntShiireTaxCalcUnit) = 2 Then
                        '店舗毎の税率別の合計を取得
                        xSql = "SELECT 店舗CD"
					    xSql = xSql & " ,SUM(標準税率対象金額) AS 標準税率対象金額"
                        xSql = xSql & " ,SUM(軽減税率対象金額) AS 軽減税率対象金額"
                        xSql = xSql & " ,SUM(非課税対象金額) AS 非課税対象金額"
                        xSql = xSql & " FROM O_FC請求書明細2023"
                        xSql = xSql & " WHERE 企業CD = " & apFCZerCd
                        xSql = xSql & " AND 請求書番号 = " & apSeikyuNo
                        xSql = xSql & " AND 合計区分 = 1"
                        xSql = xSql & " AND 請求区分 = 0"
                        xSql = xSql & " AND 店舗CD = " & xBakTenpoCd
                        xSql = xSql & " GROUP BY 店舗CD"

                        Select Case cfMkArraySearchData(xSql,xRecCont,xTenpoZeiritsubetsuTbl,False)
		                Case SQL_NG
		                'エラー時の処理
			                asHTMLComment(xSql)
			                Call asDisplayMsg(1021)
			                call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			                Exit Function
		                Case SQL_DATA_NONE
		                'データ無し処理 なし
		                Case SQL_SUCCESS
                            '店舗10%対象合計挿入
                            If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOHYOUJUN)) then
						        Call asDisplayMsg(1062)
						        Exit Function
					        End If
                            '店舗8%対象合計挿入
                            If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOKEIGEN)) then
						        Call asDisplayMsg(1062)
						        Exit Function
					        End If
                            '店舗非課税対象合計挿入
                            If Not(afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							        xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPOHIKAZEI)) then
						        Call asDisplayMsg(1062)
						        Exit Function
					        End If
                        End Select
                    End If
				Else
					If agintGokeiShiire = 0 AND agintGokeiHiduke = 1 Then
						'店舗仕入合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
							Call asDisplayMsg(1062)
							Exit Function
						End If
					End If
					'店舗請求合計挿入
					If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
						Call asDisplayMsg(1062)
						Exit Function
					End If
				End If
				'店舗計挿入
				If Not(afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
						xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
					Call asDisplayMsg(1062)
					Exit Function
				End If
			End If
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆
		End Select
		xSql = "SELECT 行番号,請求項目,請求金額,消費税 FROM O_FC請求書明細2023"
		xSql = xSql & " "
		xSql = xSql & "WHERE 企業CD=" & apFCZerCd
		xSql = xSql & " AND 請求書番号=" & apSeikyuNo
		xSql = xSql & " AND 合計区分=0 AND 請求区分=0"
		Select Case cfMkArraySearchData(xSql,xRecCont,xMeisaiData,False)
		Case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			Call asDisplayMsg(1063)
			call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			'asHTMLComment(xSql)
			'Call asDisplayMsg(2063)
			'Exit Function
		Case SQL_SUCCESS
			If xGyosuu Mod agIntMaxGyosuu <> 1 Then
				Call afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,"",xBakShiireCd,xGyosuu)
			End If
			For xMeisaiIdx = 0 To UBound(xMeisaiData,2)
				xGyoNo = xMeisaiData(0, xMeisaiIdx)				'行番号
				xKoumoku = xMeisaiData(1, xMeisaiIdx)			'請求項目
				xKingaku = CLng(xMeisaiData(2, xMeisaiIdx))		'請求金額
				xShohizei = CLng(xMeisaiData(3, xMeisaiIdx))	'消費税
				xZeikomi = xKingaku + xShohizei
				xShohizei = 0
				xZeikomi = 0
				xBakTenpoCd=0
				xSql = apCommonSql
				xSql = xSql & "," & xBakTenpoCd    	'店舗CD
				xSql = xSql & ",''"					'店舗名称
				xSql = xSql & ",0"					'仕入先CD
				xSql = xSql & ",''"					'仕入先名称
				xSql = xSql & ",-1"					'伝票番号
				xSql = xSql & ",''"					'日付
				xSql = xSql & "," & xGyoNo			'行番号
				xSql = xSql & ",'" & xKoumoku & "'"	'請求項目
				xSql = xSql & ",-1"					'仕入数量
				xSql = xSql & ",''"					'単価単位名称
				xSql = xSql & "," & xShohizei		'消費税
				xSql = xSql & "," & xKingaku		'請求金額
				xSql = xSql & "," & xZeikomi		'金額
				xSql = xSql & "," & xShohizei		'消費税
				xSql = xSql & ",0"					'伝票枚数
				xSql = xSql & "," & xGyosuu			'表示順
				Select Case agintDenpyoTani
				Case 0,1	'伝票出力単位：明細,伝票
					xSql = xSql & ",3"				'レコード種別（3:請求明細行）
				Case 2	'伝票出力単位：合計のみ
					xSql = xSql & ",8"				'レコード種別（8:合計のみ：請求明細行）
				End Select
				xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
				xSql = xSql & "," & xBakKigyoCd
				xSql = xSql & ",''"
				xSql = xSql & ",''"
                If apStartReducedTaxRateFlg Then
                    xSql = xSql & "," & xMeisaiKeyData(16, xIdx)    '消費税率
                End If
				xSql = xSql & ")"
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					call asDisplayMsg(1064)
					call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
					exit function
				End If
				On Error Goto 0
				xGyosuu = xGyosuu + 1
			Next
		End Select
	End Select
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
'DEBUG用
'Response.End
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆　　　　　　　　　　　　　　　最終合計　　　　　　　　　　　　　　☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'帳尻合わせ(1行目時)
	if xGyosuu <> 1 then
		If apintPageSaisyukei = 1 Then
			'最終計改頁
			If Not(afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
				Call asDisplayMsg(1070)
				exit function
			end If
		else		
			If Not(afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xGyosuu)) Then
				Call asDisplayMsg(1071)
				exit function
			end If
		end if
	end If
	
	'--------'最終計部 売上金額合計ヘッダー用
	if apintRoyalFlg = 1 and gyoTyosei = 0 then
		xGyosuu = xGyosuu + 1
		gyoTyosei = 1
	end if

	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【仕入額合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)			
				apShohizei(KEY_KIGYO) = 0           
                If apIntSeikyuTaxCalcMethod = 2 Then
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合、請求金額には税込金額が入っている
                    apZeikomi(KEY_KIGYO) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税抜金額は使用しないので0
                    apKingaku(KEY_KIGYO) = 0
                Else
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                    apKingaku(KEY_KIGYO) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税込金額は使用しないので0
				    apZeikomi(KEY_KIGYO) = 0
                End If
				If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_KIGYO,xBakHiduke)) Then
					Call asDisplayMsg(1072)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next
	
	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If left(agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx),7) = "【ロイヤリティ" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)			
				apShohizei(KEY_ROYAL) = 0
                If apIntSeikyuTaxCalcMethod = 2 Then
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合、請求金額には税込金額が入っている
                    apZeikomi(KEY_ROYAL) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税抜金額は使用しないので0
                    apKingaku(KEY_ROYAL) = 0
                Else
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                    apKingaku(KEY_ROYAL) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税込金額は使用しないので0
				    apZeikomi(KEY_ROYAL) = 0
                End If
				If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_ROYAL,xBakHiduke)) Then
					Call asDisplayMsg(1073)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next	
	
	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【その他請求額合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)		
				apShohizei(KEY_SEIKYU) = 0
                If apIntSeikyuTaxCalcMethod = 2 Then
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合、請求金額には税込金額が入っている
                    apZeikomi(KEY_SEIKYU) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税抜金額は使用しないので0
                    apKingaku(KEY_SEIKYU) = 0
                Else
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                    apKingaku(KEY_SEIKYU) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税込金額は使用しないので0
				    apZeikomi(KEY_SEIKYU) = 0
                End If
				If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU,xBakHiduke)) Then
					Call asDisplayMsg(1073)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next

    For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【値引合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)		
				apShohizei(KEY_NEBIKI) = 0
                If apIntSeikyuTaxCalcMethod = 2 Then
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合、請求金額には税込金額が入っている
                    apZeikomi(KEY_NEBIKI) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税抜金額は使用しないので0
                    apKingaku(KEY_NEBIKI) = 0
                Else
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
                    apKingaku(KEY_NEBIKI) = CCur(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税込金額は使用しないので0
				    apZeikomi(KEY_NEBIKI) = 0
                End If
				If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_NEBIKI,xBakHiduke)) Then
					Call asDisplayMsg(1074)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next
	
    If apStartReducedTaxRateFlg Then  
        For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		    If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			    If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【10%対象合計】" And CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) <> 0 Then
				    xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)

                    If apIntSeikyuTaxCalcMethod = 2 Then
                        'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                        '税込金額 = 請求金額
                        apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                        '税抜金額 = 請求金額 - 消費税
                        apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) - CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
                    Else
                        'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合             
                        '税込金額 = 請求金額 + 消費税
                        apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) + CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
                        '税抜金額 = 請求金額
                        apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    End If

                    '消費税
				    apShohizei(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))

				    If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU,xBakHiduke)) Then
					    Call asDisplayMsg(1073)
					    Exit Function
				    End If
				    Exit For
			    End If
		    End If
	    Next

        For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		    If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			    If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【8%対象合計】" And CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) <> 0 Then
				    xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)

                    If apIntSeikyuTaxCalcMethod = 2 Then
                        'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                        '税込金額 = 請求金額
                        apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                        '税抜金額 = 請求金額 - 消費税
                        apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) - CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))                 
                    Else
                        'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合             
                        '税込金額 = 請求金額 + 消費税
                        apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) + CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
                        '税抜金額 = 請求金額
                        apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    End If

                    '消費税
				    apShohizei(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))

				    If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU,xBakHiduke)) Then
					    Call asDisplayMsg(1073)
					    Exit Function
				    End If
				    Exit For
			    End If
		    End If
	    Next

        For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		    If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			    If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【非課税対象合計】" And CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) <> 0 Then
				    xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)
				    apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				    apShohizei(KEY_SEIKYU) = 0
				    apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				    If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU,xBakHiduke)) Then
					    Call asDisplayMsg(1073)
					    Exit Function
				    End If
				    Exit For
			    End If
		    End If
	    Next
        
        '不課税対象合計の追加
        For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		    If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			    If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【不課税対象合計】" And CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) <> 0 Then
				    xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)
				    apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				    apShohizei(KEY_SEIKYU) = 0
				    apZeikomi(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				    If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU,xBakHiduke)) Then
					    Call asDisplayMsg(1073)
					    Exit Function
				    End If
				    Exit For
			    End If
		    End If
	    Next
    End If
	
	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【御請求合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)

                If apIntSeikyuTaxCalcMethod = 2 Then
                    'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
                    '税込金額 = 請求金額
                    apZeikomi(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                    '税抜金額 = 請求金額 - 消費税
                    apKingaku(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) - CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
                Else
                    'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合             
                    '税込金額 = 請求金額 + 消費税
                    apZeikomi(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx)) + CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
                    '税抜金額 = 請求金額
                    apKingaku(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
                End If

                '消費税
				apShohizei(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))

				If Not(afInsertGokeiData(0,0,"",0,"",xGyosuu,xKoumoku,KEY_TOTAL,xBakHiduke)) Then
					Call asDisplayMsg(1075)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next
	'☆☆☆　Satus表示　☆☆☆☆
		call csSetPGSTATUS_Bar(2)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'↓SVF側で足りない行分の出力はできるので処理を外す by M.Iiduka 11.3.8
	' 最終行まで空行挿入
'	If Not(afInsertBlankData(0,0,0,xGyosuu)) Then
'		Call asDisplayMsg(1079)
'		Exit Function
'	End If
	

	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆　　　　　　　　　ﾛｲﾔﾘﾃｨ出力時→売上ﾃﾞｰﾀをUPDATE　　　　　　　　　☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆	
	
	if apintRoyalFlg = 1 then


            xSql = "SELECT 企業CD,店舗CD FROM M_店舗"
		    xSql = xSql & "  WHERE 企業CD=" & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd
		    If CInt(apTenpoUnitTenpoCd) <> 0 Then
		        '請求書出力単位=店舗単位の場合、[A_日別売上F]売上金額の取得を該当店舗のみにする
		        xSql = xSql & "  AND 店舗CD=" & apTenpoUnitTenpoCd
		    End If
		    xSql = xSql & "  UNION"
		    xSql = xSql & "  SELECT 企業CD,店舗CD FROM M_店舗"
		    xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & apFCZerCd & " AND 企業CD = " & apFCZeeCd
		    If CInt(apTenpoUnitTenpoCd) <> 0 Then
		        '請求書出力単位=店舗単位の場合、[A_日別売上F]売上金額の取得を該当店舗のみにする
		        xSql = xSql & "  AND 店舗CD=" & apTenpoUnitTenpoCd
		    End If
		    Select Case cfMkArraySearchData(xSql,xTempCnt,xTempTbl,False)
		    Case SQL_NG
		    'エラー時の処理
			    asHTMLComment(xSql)
			    Call asDisplayMsg(1020)
			    call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			    Exit Function
		    Case SQL_DATA_NONE
			    Call asDisplayMsg(1020)
			    Exit Function
		    end select
	
		Dim xSqlGokei
		
		for xIdx = 0 to ubound(xTempTbl,2)
            xSql = "Update SVO_FC請求書発行2023 set "
			xSql = xSql & "売上金額=(select "
			if cint(xUriageKbn) = 0 then 
				xSql = xSql & " isnull(sum(総売上),0) "
			else
				xSql = xSql & " isnull(sum(純売上),0) "
			end if
			xSql = xSql & "from A_日別売上F "
			xSql = xSql & "where 企業CD=" & xTempTbl(0,xIdx)
			xSql = xSql & "  and 店舗CD=" & xTempTbl(1,xIdx)
			xSql = xSql & "  and 売上日 between '" & xUriageDateFr & "' and '" & xUriageDateTo & "'"
			xSql = xSql & ") "
			xSql = xSql & "where SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & "  and 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & "  and 請求書番号=" & apSeikyuNo
			xSql = xSql & "  and 企業CD=" & xTempTbl(0,xIdx)
			xSql = xSql & "  and 店舗CD=" & xTempTbl(1,xIdx)
	
			objConn.EXECUTE xSql
			If err<>0 Then
				asHTMLComment(xSql)
				call asDisplayMsg(1064)
				call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
				exit function
			End If
			
			'合計出力用
			If xIdx <> 0 Then
				xSqlGokei = xSqlGokei & " OR "
			End If
			xSqlGokei = xSqlGokei & "(企業CD=" & xTempTbl(0, xIdx)
			xSqlGokei = xSqlGokei & " AND 店舗CD=" & xTempTbl(1, xIdx) & ")"
			
		next

		'対象店舗合計    
        If CInt(apTenpoUnitTenpoCd) = 0 Then
            '店舗単位の請求書以外では対象店舗合計の売上金額表示用に売上金額のUPDATEをする
	        xSql = "Update SVO_FC請求書発行2023 set "
		    xSql = xSql & "売上金額=(select "
		    if cint(xUriageKbn) = 0 then 
			    xSql = xSql & " isnull(sum(総売上),0) "
		    else
			    xSql = xSql & " isnull(sum(純売上),0) "
		    end if
		    xSql = xSql & "from A_日別売上F "
		    xSql = xSql & "where (" & xSqlGokei & ")"
		    xSql = xSql & "  and 売上日 between '" & xUriageDateFr & "' and '" & xUriageDateTo & "'"
		    xSql = xSql & ") "
		    xSql = xSql & "where SESSIONID='" & CStr(Session.SessionID) & "'"
		    xSql = xSql & "  and 作成日時='" & agstrSystemDate & "'"
		    xSql = xSql & "  and 請求書番号=" & apSeikyuNo
		    xSql = xSql & "  and 店舗CD=0"

		    objConn.EXECUTE xSql
		    If err<>0 Then
			    asHTMLComment(xSql)
			    call asDisplayMsg(1064)
			    call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			    exit function
		    End If
        End If
        
	    xSql = "Update SVO_FC請求書発行2023  "
		xSql = xSql & " set ﾛｲﾔﾘﾃｨ出力区分=1"		
		xSql = xSql & "where SESSIONID='" & CStr(Session.SessionID) & "'"
		xSql = xSql & "  and 作成日時='" & agstrSystemDate & "'"
		xSql = xSql & "  and 請求書番号=" & apSeikyuNo	
	
		objConn.EXECUTE xSql
		If err<>0 Then
			asHTMLComment(xSql)
			call asDisplayMsg(1064)
			call csOutputLogTxt(err.number, "afCreateWkSeikyuNo(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			exit function
		End If	
	
	end if
	
	afCreateWkSeikyuNo = True
	
End Function


Sub asGetCommonInsertSql(xSeikyuNo,xZeeIdx,xKingakuIdx,xZerIdx)
'************************************************************************
'*  関数名      : Sub asGetCommonInsertSql()
'*  版数        : 001
'*  機能概要    : 共通SQL取得
'*              : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : Rev 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403） by 戸田
'************************************************************************

    apCommonSql = "INSERT INTO SVO_FC請求書発行2023 "
	apCommonSql = apCommonSql & " (SESSIONID,作成日時,請求書番号,請求元郵便番号,請求元住所１"
	apCommonSql = apCommonSql & ",請求元住所２,請求元電話番号,請求元FAX番号,請求元名称,振込先銀行,振込先支店"
	apCommonSql = apCommonSql & ",項目太字ﾌﾗｸﾞ1,項目太字ﾌﾗｸﾞ2,項目太字ﾌﾗｸﾞ3,項目入力ﾌﾗｸﾞ"
	apCommonSql = apCommonSql & ",振込口座,請求先郵便番号,請求先住所１,請求先住所２,請求先電話番号,請求先FAX番号"
	apCommonSql = apCommonSql & ",請求先名称,請求締日,請求先企業CD,前回請求額,入金額,振込手数料,調整額,差引繰越金額,今回請求額"
    apCommonSql = apCommonSql & ",今回請求消費税額,今回請求額合計,支払期日,請求消費税計算方法,適格請求書発行事業者登録番号"
    apCommonSql = apCommonSql & ",ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分,印影画像ﾌｧｲﾙﾊﾟｽ,店舗CD,店舗名称,仕入先CD,仕入先名称,伝票番号"
	apCommonSql = apCommonSql & ",日付,行番号,項目,数量,単価単位,単価,税抜金額,税込金額,消費税,伝票枚数,表示順,種別"
	apCommonSql = apCommonSql & ",改頁Key,企業CD,企業食材CD,業者食材CD"
    If apStartReducedTaxRateFlg Then
        apCommonSql = apCommonSql & ",消費税率"
    End If
    apCommonSql = apCommonSql & ") VALUES"
	apCommonSql = apCommonSql & "('" & CStr(Session.SessionID) & "'"
	apCommonSql = apCommonSql & ",'" & agstrSystemDate & "'"
	apCommonSql = apCommonSql & ",'" & xSeikyuNo & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_YUUBIN,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SHOZAI1,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SHOZAI2,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_TEL,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_FAX,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_MEISHOU,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_GINKOU,xZerIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SITEN,xZerIdx) & "'"
	apCommonSql = apCommonSql & "," & Cint(agZerData(ZER_BOLDFLG1,xZerIdx))
	apCommonSql = apCommonSql & "," & Cint(agZerData(ZER_BOLDFLG2,xZerIdx))
	apCommonSql = apCommonSql & "," & Cint(agZerData(ZER_BOLDFLG3,xZerIdx))
	apCommonSql = apCommonSql & "," & Cint(agZerData(ZER_INPUTFLG,xZerIdx))
	if agZerData(ZER_SYUBETU,xZerIdx) = "0" then
		apCommonSql = apCommonSql & ",'（普通）" & agZerData(ZER_KOUZA,xZerIdx) & "'"
	elseif agZerData(ZER_SYUBETU,xZerIdx) = "1" then
		apCommonSql = apCommonSql & ",'（当座）" & agZerData(ZER_KOUZA,xZerIdx) & "'"
	else
		apCommonSql = apCommonSql & ",'" & agZerData(ZER_KOUZA,xZerIdx) & "'"
	end if
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_YUUBIN,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_SHOZAI1,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_SHOZAI2,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_TEL,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_FAX,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agZeeData(ZEE_MEISHOU,xZeeIdx) & "'"
	apCommonSql = apCommonSql & ",'" & agKingakuData(KINGAKU_SIMEBIRPT,xKingakuIdx) & "'"
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_ZENKAI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_NYUKIN,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_TESUURYO,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_CHOSEI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_SABIKI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_KONKAI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_KONZEI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx)
	apCommonSql = apCommonSql & ",'" & agKingakuData(KINGAKU_SIHARAIBIRPT,xKingakuIdx) & "'"
    apCommonSql = apCommonSql & "," & apIntSeikyuTaxCalcMethod '請求消費税計算方法

    '請求締日がM_ｺﾝﾄﾛｰﾙ．適格請求書開始日以降ならワークテーブルに適格請求書発行事業者登録番号を登録
    If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then 
        apCommonSql = apCommonSql & ",'" & agZerData(ZER_INVOICENUMBER,xZerIdx) & "'" '適格請求書発行事業者登録番号
    Else
        apCommonSql = apCommonSql &  ",''"
    End If
    
    Select Case CLng(agintSeikyusyoKbn) '請求書区分
        Case 1 '一括
            If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then
            '請求締日が適格請求書開始日以降の場合
                If agZerData(ZER_INVOICENUMBER,xZerIdx) = "" Or CLng(agintDenpyoTani) = 2 Then
                '適格請求書発行事業者登録番号が取得できない、または伝票単位：合計のみ
                    apCommonSql = apCommonSql & ",1" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 1:不可メッセージ
                Else 
                    apCommonSql = apCommonSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
                End If
            Else
            '請求締日が適格請求書開始日より前の場合
                apCommonSql = apCommonSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
            End If

        Case 2 '仕入分のみ
            If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then
                If agZerData(ZER_INVOICENUMBER,xZerIdx) = "" Or CLng(agintDenpyoTani) = 2  Then
                '適格請求書発行事業者登録番号が取得できない、または伝票単位：合計のみ
                    apCommonSql = apCommonSql & ",1" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 1:不可メッセージ
                Else                  
                    If CLng(apIntShiireTaxCalcUnit) = 1 Then '仕入分消費税計算単位が1:請求単位の場合                       
                        apCommonSql = apCommonSql & ",2" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 2:仕入分消費税計算単位が請求のメッセージ
                    Else  '仕入分消費税計算単位が2:伝票単位の場合
                        apCommonSql = apCommonSql & ",3" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 3:仕入分消費税計算単位が伝票のメッセージ
                    End If  
                End If
            Else
                '請求締日が適格請求書開始日より前の場合
                apCommonSql = apCommonSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
            End If         

        Case 3 '仕入分以外のみ
            If CDate(apSeikyuShimebi) >= CDate(apstrInvoiceStartDate) Then
                If agZerData(ZER_INVOICENUMBER,xZerIdx) = "" Then
                '適格請求書発行事業者登録番号が取得できない場合
                    apCommonSql = apCommonSql & ",1" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 1:不可メッセージ
                Else 
                    apCommonSql = apCommonSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
                End If
            Else
            '請求締日が適格請求書開始日より前の場合
                apCommonSql = apCommonSql & ",0" 'ｲﾝﾎﾞｲｽ利用可否ﾒｯｾｰｼﾞ区分 0:出力しない   
            End If
    End Select

    apCommonSql = apCommonSql & " ,'" & afGetSealImpressionPath & "'"

End Sub


Function afGetNyukinInsertSql(xHiduke,xKingaku,xGyosuu)
'************************************************************************
'*  関数名      : Function afGetNyukinInsertSql()
'*  版数        : 001
'*  機能概要    : 入金用SQL取得
'************************************************************************
Dim xSql
	
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行2023 VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & ",-1,'',0,''"	'店舗CD,店舗名称,仕入先CD,仕入先
	xSql = xSql & ",-1"			'伝票番号
	if Right(xHiduke, 2) = "99" then
		xSql = xSql & ",''"
	else
		xSql = xSql & ",'" & xHiduke & "'"
	end if
	xSql = xSql & ",0"			'行番号
    If agintDenpyoTani = 0 Then
	    xSql = xSql & ",'" & xHiduke & " 入金'"   '項目
    Else
        xSql = xSql & ",'入金'"	'項目
    End If
	xSql = xSql & ",-1,'',0"	'数量,単価単位,単価

    If apIntSeikyuTaxCalcMethod = 1 Then
        'M_FC管理2023.請求消費税計算方法が1:税抜金額の積み上げの場合
	    xSql = xSql & "," & xKingaku'税抜金額（※入金データなので税額は関係なし。SVF表示の都合上）
	    xSql = xSql & ",0"       '税込金額
    Else
        'M_FC管理2023.請求消費税計算方法が2:税込金額の積み上げの場合
        xSql = xSql & ",0"       '税抜金額
	    xSql = xSql & "," & xKingaku'税込金額（※入金データなので税額は関係なし。SVF表示の都合上）
    End If

	xSql = xSql & ",0"		    '消費税
	xSql = xSql & ",0"			'伝票枚数
	xSql = xSql & "," & xGyosuu
	if agintDenpyoTani = 2 then
		xSql = xSql & ",8"			'レコード種別（8:合計のみ：入金明細行）
	else
		xSql = xSql & ",3"			'レコード種別（3:入金明細行）
	end if
	xSql = xSql & "," & MAX_GYOSUU
	xSql = xSql & ",0"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
    If apStartReducedTaxRateFlg Then
        xSql = xSql & ",NULL"   '消費税率
    End If
	xSql = xSql & ")"
	
	afGetNyukinInsertSql = xSql
	
End Function

Function afGetSeikyuTenpoSql(xFCZerCd,xSeikyuNo)
'************************************************************************
'*  関数名      : Function afGetNotGetTenpoSql()
'*  版数        : 001
'*  機能概要    : '請求書区分：3（仕入分以外のみ）かつ伝票単位=合計のみかつ合計出力単位_店舗がOFFの場合
'*                ロイヤリティ出力時にO_FC請求書明細2023から未取得の店舗をSQL上で取得できないため、このSQLで取得
'************************************************************************
Dim xSql
	
	xSql = "SELECT"	
	xSql = xSql & " O_FC請求書明細2023.対象店舗企業CD AS PKey1"	
    xSql = xSql & " ,O_FC請求書明細2023.店舗CD AS 店舗CD"	
    xSql = xSql & " FROM O_FC請求書明細2023"
    xSql = xSql & " WHERE O_FC請求書明細2023.企業CD = " & xFCZerCd
    xSql = xSql & " AND 請求書番号 = " & xSeikyuNo
    xSql = xSql & " AND 合計区分 = 0"
    xSql = xSql & " AND 請求区分 = 1"

	afGetSeikyuTenpoSql = xSql
	
End Function

Function afInsertGokei(xZeeIdx,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke,xBakTenpoNm,xBakShiireNm,ByRef xGyosuu,xKey)
'************************************************************************
'*  関数名      : function afInsertGokei()
'*  機能概要    : 請求書レポート発行用ワークに合計行を挿入する（日付計、仕入先計、店舗計専用）
'*  戻り値      : True:成功、False:エラー発生
'*              : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
Dim xKoumoku
Dim xTempFlg
	'asHTMLComment("afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,xBakTenpoNm,xBakShiireNm,xGyosuu," & xKey & ")")
	afInsertGokei = True
	Select Case xKey
	Case IRE_HIDUKE
		'日付仕入計挿入
		apKingaku(KEY_HIDUKE) = apKingaku(IRE_HIDUKE)

		apShohizei(KEY_HIDUKE) = apShohizei(IRE_HIDUKE)
		If apKingaku(IRE_HIDUKE) <> 0 Then
			If Right(xBakHiduke, 2) = "99" Then
				xKoumoku = "《" & Left(xBakHiduke, 7) & "　仕入計》"
			Else
				xKoumoku = "《" & xBakHiduke & "　仕入計》"
			End If
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_HIDUKE,xBakHiduke)) Then
				afInsertGokei = False
			End If
		End If
	Case SEI_HIDUKE
		'日付請求計挿入
		If apKingaku(KEY_HIDUKE) <> 0 Then
			apKingaku(KEY_HIDUKE) = apKingaku(KEY_HIDUKE) + apKingaku(SEI_HIDUKE)
			If apShohizei(KEY_HIDUKE) <> 0 AND apShohizei(SEI_HIDUKE) <> 0 Then
				apShohizei(KEY_HIDUKE) = apShohizei(KEY_HIDUKE) + apShohizei(SEI_HIDUKE)
			Else
				apShohizei(KEY_HIDUKE) = 0
			End If
		End If
		If apKingaku(SEI_HIDUKE) <> 0 Then
			If Right(xBakHiduke, 2) = "99" Then
				xKoumoku = "《" & Left(xBakHiduke, 7) & "　請求計》"
			Else
				xKoumoku = "《" & xBakHiduke & "　請求計》"
			End If
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,SEI_HIDUKE,xBakHiduke)) Then
				afInsertGokei = False
			End If
		End If
	Case KEY_SHIIRE
		'仕入先計挿入
		If IsNull(xBakShiireNm) Then
			xKoumoku = "【仕入合計】"
		Else
			xKoumoku = "【" & xBakShiireNm & "　仕入合計】"
		End If
		If apKingaku(KEY_SHIIRE) <> 0 Then
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,KEY_SHIIRE,xBakHiduke)) Then
				afInsertGokei = False
			End If
		End If
	Case IRE_TENPO
		'店舗仕入合計挿入
        If CInt(apTenpoUnitTenpoCd) = 0 Then
            '企業単位請求書の場合
		    apKingaku(KEY_TENPO) = apKingaku(IRE_TENPO)
		    apShohizei(KEY_TENPO) = apShohizei(IRE_TENPO)
		    If apKingaku(IRE_TENPO) <> 0 Then
			    If IsNull(xBakTenpoNm) Then
				    xKoumoku = "《仕入合計》"
			    Else
				    xKoumoku = "《" & xBakTenpoNm & "　仕入合計》"
			    End If
			    If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_TENPO,xBakHiduke)) Then
				    afInsertGokei = False
			    End If
		    End If
        End If
	Case SEI_TENPO
		'店舗請求合計挿入
        If CInt(apTenpoUnitTenpoCd) = 0 Then
            '企業単位請求書の場合
		    apKingaku(KEY_TENPO) = apKingaku(KEY_TENPO) + apKingaku(SEI_TENPO)
		    apShohizei(KEY_TENPO) = apShohizei(KEY_TENPO) + apShohizei(SEI_TENPO)
		    If apKingaku(SEI_TENPO) <> 0 Then
			    If IsNull(xBakTenpoNm) Then
				    xKoumoku = "《請求合計》"
			    Else
				    xKoumoku = "《" & xBakTenpoNm & "　請求合計》"
			    End If
			    If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,SEI_TENPO,xBakHiduke)) Then
				    afInsertGokei = False
			    End If
		    End If
        End If
	Case KEY_TENPO
		'店舗計挿入
        If CInt(apTenpoUnitTenpoCd) = 0 Then
            '企業単位請求書の場合
		    If apKingaku(KEY_TENPO) <> 0 Then
			    apZeikomi(KEY_TENPO) = apKingaku(KEY_TENPO) + apShohizei(KEY_TENPO)
			    If IsNull(xBakTenpoNm) Then
                    '店舗名称が入っていない場合、企業への請求合計の出力になるが、請求合計と内容が被るため何も出力しない
                    Exit Function
			    Else
				    xKoumoku = "【" & xBakTenpoNm & "　合計】"
			    End If
			    If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,KEY_TENPO,xBakHiduke)) Then
				    afInsertGokei = False
			    End If
		    End If
        End If
	End Select
End Function

Function afInsertGokeiTenpoZeiritsu(xTenpoZeiritsubetsuTbl,xBakKigyoCd,xBakTenpoCd,xBakShiireCd,xBakHiduke,xBakTenpoNm,xBakShiireNm,ByRef xGyosuu,xKey)
'************************************************************************
'*  関数名      : function afInsertGokeiTenpoZeiritsu()
'*  機能概要    : 請求書レポート発行用ワークに店舗毎の税率別合計行を挿入する
'*  戻り値      : True:成功、False:エラー発生
'*              : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xKoumoku
Dim xTempFlg

	afInsertGokeiTenpoZeiritsu = True
	Select Case xKey
    Case IRE_TENPOHYOUJUN
		'店舗毎の仕入分標準税率計挿入
        If CLng(xTenpoZeiritsubetsuTbl(1,0)) <> 0 Then
            If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                '請求消費税計算方法が1:税抜金額の積み上げ の場合
                apKingaku(IRE_TENPOHYOUJUN) = CLng(xTenpoZeiritsubetsuTbl(1,0))
            Else
                '請求消費税計算方法が2:税込金額の積み上げ の場合
                apZeikomi(IRE_TENPOHYOUJUN) = CLng(xTenpoZeiritsubetsuTbl(1,0))
            End If

			If IsNull(xBakTenpoNm) Then
				xKoumoku = "【店舗10%対象合計】"
			Else
				xKoumoku = "【" & xBakTenpoNm & "　10%対象合計】"
			End If
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_TENPOHYOUJUN,xBakHiduke)) Then
				afInsertGokeiTenpoZeiritsu = False
			End If
		End If
    Case IRE_TENPOKEIGEN
		'店舗毎の仕入分軽減税率計挿入
        If CLng(xTenpoZeiritsubetsuTbl(2,0)) <> 0 Then
            If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                '請求消費税計算方法が1:税抜金額の積み上げ の場合
                apKingaku(IRE_TENPOKEIGEN) = CLng(xTenpoZeiritsubetsuTbl(2,0))
            Else
                '請求消費税計算方法が2:税込金額の積み上げ の場合
                apZeikomi(IRE_TENPOKEIGEN) = CLng(xTenpoZeiritsubetsuTbl(2,0))
            End If

    		If IsNull(xBakTenpoNm) Then
				xKoumoku = "【店舗8%対象合計】"
			Else
				xKoumoku = "【" & xBakTenpoNm & "　8%対象合計】"
			End If
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_TENPOKEIGEN,xBakHiduke)) Then
				afInsertGokeiTenpoZeiritsu = False
			End If
		End If
    Case IRE_TENPOHIKAZEI
		'店舗毎の仕入分非課税計挿入
        If CLng(xTenpoZeiritsubetsuTbl(3,0)) <> 0 Then
            If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                '請求消費税計算方法が1:税抜金額の積み上げ の場合
                apKingaku(IRE_TENPOHIKAZEI) = CLng(xTenpoZeiritsubetsuTbl(3,0))
            Else
                '請求消費税計算方法が2:税込金額の積み上げ の場合
                apZeikomi(IRE_TENPOHIKAZEI) = CLng(xTenpoZeiritsubetsuTbl(3,0))
            End If

    		If IsNull(xBakTenpoNm) Then
				xKoumoku = "【店舗非課税対象合計】"
			Else
				xKoumoku = "【" & xBakTenpoNm & "　非課税対象合計】"
			End If
			If Not(afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_TENPOHIKAZEI,xBakHiduke)) Then
				afInsertGokeiTenpoZeiritsu = False
			End If
		End If
	End Select
End Function

function afInsertGokeiData(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,ByRef xGyosuu,xKoumoku,xKey,xBakHizuke)
'************************************************************************
'*  関数名      : function afInsertGokeiData()
'*  版数        : 001
'*  機能概要    : 請求書レポート発行用ワークに合計行を挿入する
'*  引数        : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakTenpoNm : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireNm : 呼び出し元から引き継いだパラメタ
'*              : ByRef xGyosuu : 呼び出し元から引き継いだパラメタ(IN/OUT)
'*              : xKoumoku : 項目名
'*              : xKey : キー
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'*              : 2024/02/05 Ver 24.2.5 V2A9-862 FC請求の適格請求書対応（２次）（s-1264） by 阿部
'************************************************************************
Dim xDenpyoNum		'伝票枚数
Dim xKingaku		'消費税対象金額計
Dim xShohizei		'消費税額
Dim xZeikomi		'合計金額
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
Dim xSetHiduke		'日付
	
	afInsertGokeiData = false
	
On Error Resume Next
	xDenpyoNum = apDenpyoNum(xKey)
	xKingaku = apKingaku(xKey)
	xShohizei = apShohizei(xKey)
	xZeikomi = apZeikomi(xKey)
	if xBakTenpoCd = 99999 then
		xBakTenpoCd = 0
	end if
'DEBUG用
'Response.Write vbCRLF & "合計行データ<textarea name=""xSql"" cols=""120"" rows=""5"">"
'Response.Write "xKoumoku=" & xKoumoku & vbCRLF
'Response.Write "xKingaku=" & xKingaku & vbCRLF
'Response.Write "xShohizei=" & xShohizei & vbCRLF
'Response.Write "xZeikomi=" & xZeikomi & "</textarea>"
	
	'----2010/04/08 Rev 10.4.8 追加 (始)----
	'ページ先頭に合計行が出力される場合は日付を空にする。先頭以外はSVFのグループサプレスで表示しないようにしている。
	Dim xTyoseiGyo	'売上金額ヘッダー調整用で作成した分の調整
	'agPageKey \ 8 Mod 2 = apintPageSaisyukei 最終計改頁
	if (agintGokeiTenpo = 0 and (agPageKey \ 8 Mod 2) = 0) or (agintGokeiTenpo = 0 and apintRoyalFlg = 1) then
		xTyoseiGyo = 1
	else
		xTyoseiGyo = 0
	end if
	if ((xGyosuu -xTyoseiGyo) mod agIntMaxGyosuu = 1) or (apGokeiHidukeNoneFlg = true) or (agintDenpyoTani = 2) then
		xSetHiduke = ""
		apGokeiHidukeNoneFlg = true
	else
		xSetHiduke = xBakHizuke
	end if
	'----2010/04/08 Rev 10.4.8 追加 (終)----
	
	' SQL文
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行(K) VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & "," & xBakTenpoCd & ",'" & xBakTenpoNm & "'"
	xSql = xSql & "," & xBakShiireCd & ",'" & xBakShiireNm & "'"
	xSql = xSql & ",-1"		'伝票番号
	xSql = xSql & ",'" & xSetHiduke & "'"		'日付
	xSql = xSql & ",-1"		'行番号
	xSql = xSql & ",'" & xKoumoku & "'"
	xSql = xSql & ",-1,''"

    If xKey = KEY_KIGYO Or xKey = KEY_ROYAL Or xKey = KEY_SEIKYU Or xKey = KEY_NEBIKI Or xKey = KEY_TOTAL Then
        '最終合計部の場合
        xSql = xSql & "," & xShohizei	'単価（消費税）
    Else
        If CLng(apIntShiireTaxCalcUnit) = 1 Then
            '仕入分消費税計算単位が1:請求単位の場合
            xSql = xSql & ",NULL"       '単価（消費税）
        Else
            '仕入分消費税計算単位が2:伝票単位の場合
            xSql = xSql & "," & xShohizei	'単価（消費税）
        End If
    End If

    If xKey = KEY_KIGYO Or xKey = KEY_ROYAL Or xKey = KEY_SEIKYU Or xKey = KEY_NEBIKI Or xKey = KEY_TOTAL Then
        '最終合計部の場合
        xSql = xSql & "," & xKingaku	'税抜金額
	    xSql = xSql & "," & xZeikomi	'税込金額
    Else
        '最終合計部以外の場合
        If CLng(apIntShiireTaxCalcUnit) = 1 Then
            '仕入分消費税計算単位が1:請求単位の場合
            If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                '請求消費税計算方法が1:税抜金額の積み上げ の場合
                xSql = xSql & "," & xKingaku	'税抜金額
	            xSql = xSql & ",0"	            '税込金額
            Else
                '請求消費税計算方法が2:税込金額の積み上げ の場合
                xSql = xSql & ",0"          	'税抜金額
	            xSql = xSql & "," & xZeikomi	'税込金額
            End If
        Else
            '仕入分消費税計算単位が2:伝票単位の場合
            '請求書区分=2(仕入分のみ)の場合
            If CLng(agintSeikyusyoKbn) = 2 Then
                xSql = xSql & "," & xKingaku    '税抜金額
	            xSql = xSql & "," & xZeikomi	'税込金額     
            Else
                If CLng(apIntSeikyuTaxCalcMethod) = 1 Then
                    '請求消費税計算方法が1:税抜金額の積み上げ の場合
                    xSql = xSql & "," & xKingaku	'税抜金額
	                xSql = xSql & ",0"	            '税込金額
                Else
                    '請求消費税計算方法が2:税込金額の積み上げ の場合
                    xSql = xSql & ",0"          	'税抜金額
	                xSql = xSql & "," & xZeikomi	'税込金額
                End If       
            End If     
        End If
    End If

    If xKey = KEY_KIGYO Or xKey = KEY_ROYAL Or xKey = KEY_SEIKYU Or xKey = KEY_NEBIKI Or xKey = KEY_TOTAL Then
        '最終合計部の場合
	    xSql = xSql & "," & xShohizei	'消費税
    Else
        If CLng(apIntShiireTaxCalcUnit) = 1 Then
            '仕入分消費税計算単位が1:請求単位の場合
            xSql = xSql & ",0"
        Else
            '仕入分消費税計算単位が2:伝票単位の場合
            xSql = xSql & "," & xShohizei	'消費税
        End If      
    End If

	xSql = xSql & "," & xDenpyoNum	'伝票枚数
	xSql = xSql & "," & xGyosuu		'表示順
	if agintDenpyoTani = 2 then

        If xKey = KEY_KIGYO Or xKey = KEY_ROYAL Or xKey = KEY_SEIKYU Or xKey = KEY_NEBIKI Or xKey = KEY_TOTAL Then
            '最終合計部の場合
            If CInt(apTenpoUnitTenpoCd) <> 0 And apTenpoSeikyuUriageGokeiLabelDelete = 0 And (CLng(agintSeikyusyoKbn) = 1 Or CLng(agintSeikyusyoKbn) = 3) Then
                '店舗単位の請求書かつ、最終合計行の一番最初の行かつ、請求書区分：一括orその他のとき

                '※何故かは分からないが、「種別」は伝票単位が「明細/伝票」の時と「合計のみ」の時で異なる
                '売上金額合計ラベルを出力するにあたって、「種別」による制御がSVFのレイアウト側に入っている
                '請求書出力単位が店舗単位の請求書を出力する際、「売上合計金額」のラベルは不要だが、
                'SVFレイアウト側の制御により実現が簡単では無かったため、応急的に、この条件の時だけ種別を変えることで、
                '売上金額合計ラベルを出力させない。（PHP化時は見直したい）
                xSql = xSql & ",1"			'レコード種別（1:合計行）
                apTenpoSeikyuUriageGokeiLabelDelete = 1
            Else
                xSql = xSql & ",6"			'レコード種別（6:合計のみ：合計行）
            End If
        Else
            xSql = xSql & ",6"			'レコード種別（6:合計のみ：合計行）
        End If

	else
		xSql = xSql & ",1"			'レコード種別（1:合計行）
	end if
	xSql = xSql & "," & MAX_GYOSUU
	xSql = xSql & "," & xBakKigyoCd
	xSql = xSql & ",''"
	xSql = xSql & ",''"
    If apStartReducedTaxRateFlg Then
        xSql = xSql & ",NULL"   '消費税率
    End If
	xSql = xSql & ")"
	
'DEBUG用
'Response.Write vbCRLF & "合計行<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call csOutputLogTxt(err.number, "afInsertGokeiData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	end if
	xGyosuu = xGyosuu + 1
	
	apKingaku(xKey) = 0
	apShohizei(xKey) = 0
	apZeikomi(xKey) = 0
	apDenpyoNum(xKey) = 0
	
	afInsertGokeiData = true
	
end function

function afInsertBlankData(xBakKigyoCd,xBakTenpoCd,xBakShiireCd,ByRef xGyosuu)
'************************************************************************
'*  関数名      : function afInsertBlankData()
'*  版数        : 001
'*  機能概要    : 最大行まで空行を挿入する
'*  引数        : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*              : ByRef xGyosuu : 呼び出し元から引き継いだパラメタ(IN/OUT)
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
	
	afInsertBlankData = false
	
    if xBakTenpoCd = 99999 then
		xBakTenpoCd = 0
	end if

    '該当の企業,店舗,仕入先のデータが存在する場合に限り、空行挿入を実行する
    If afExistsWorkDataByKigyoTenpoShiiresaki(xBakKigyoCd,xBakTenpoCd,xBakShiireCd) Then
	    Do While xGyosuu Mod agIntMaxGyosuu <> 1
		    if Not(afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,"",xBakShiireCd,xGyosuu)) then
			    exit function
		    end if
		    'xGyosuu = xGyosuu + 1 はafInsertBlankLineで処理
	    Loop
    End If
	
	afInsertBlankData = true
	
end function

function afInsertBlankLine(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,ByRef xGyosuu)
'************************************************************************
'*  関数名      : function afInsertBlankLine()
'*  版数        : 001
'*  機能概要    : 空行を一行挿入する
'*  引数        : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*              : xBakTenpoNm : 呼び出し元から引き継いだパラメタ
'*              : ByRef xGyosuu : 呼び出し元から引き継いだパラメタ(IN/OUT)
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
	afInsertBlankLine = false
	
On Error Resume Next
    
    '空行挿入を実行する
    If Not afInsertBlankLineMain(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xGyosuu) Then
        Exit Function
    End If
	
	if CStr(agintHeader)="0" and CStr(agIntHeaderNoneFlg)="0" then '２頁目以降のヘッダーなしの場合
		if CInt(MAX_GYOSUU) <= CInt(xGyosuu) then
			agIntHeaderNoneFlg = 1
			xGyosuu = xGyosuu + (MAX_GYOSUU2 - MAX_GYOSUU + 1)
			agIntMaxGyosuu = MAX_GYOSUU2
		else
			xGyosuu = xGyosuu + 1
		end if
	else
		xGyosuu = xGyosuu + 1
	end if	
	
	afInsertBlankLine = true
	
end function

Function afInsertBlankLineMain(xBakKigyoCd,xBakTenpoCd,xBakTenpoNm,xBakShiireCd,ByRef xGyosuu)
'************************************************************************
'*  関数名      : function afInsertBlankLineMain()
'*  版数        : 001
'*  機能概要    : 空行を一行挿入する
'*  引数        : xBakKigyoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakTenpoNm : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
    afInsertBlankLineMain = false

	' SQL文
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行2023 VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & "," & xBakTenpoCd & ",'" & xBakTenpoNm & "'," & xBakShiireCd & ",''"
	xSql = xSql & ",-1"		'伝票番号
	xSql = xSql & ",''"		'日付
	xSql = xSql & ",-1,''"	'行番号,項目
	xSql = xSql & ",-1,''"	'数量,単価単位
	xSql = xSql & ",-1"		'単価（消費税）
	xSql = xSql & ",-1"		'明細金額
	xSql = xSql & ",0,0"	'金額,消費税
	xSql = xSql & ",0"		'伝票枚数
	xSql = xSql & "," & xGyosuu '表示順
	if agintDenpyoTani = 2 then
		xSql = xSql & ",7"				'レコード種別（7:合計のみ：空行）
	else
		xSql = xSql & ",2"				'レコード種別（2:空行）
	end if
	xSql = xSql & "," & MAX_GYOSUU
	xSql = xSql & "," & xBakKigyoCd
	xSql = xSql & ",''"
	xSql = xSql & ",''"
    If apStartReducedTaxRateFlg Then
        xSql = xSql & ",NULL"   '消費税率
    End If
	xSql = xSql & ")"
	
On Error Resume Next
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call csOutputLogTxt(err.number, "afInsertBlankLineMain(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	End If
	
	afInsertBlankLineMain = true
	
End Function

'************************************************************************
'*  関数名      : Function afExistsWorkDataByKigyoTenpoShiiresaki()
'*  機能概要    : 企業,店舗,仕入先単位でのワークデータの存在確認を行う
'*  引数        : vKigyoCode : 企業CD
'*              : vTenpoCode : 店舗CD
'*              : vShiireCd  : 仕入先CD
'*  戻り値      : True:データ有り , False:データ無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Function afExistsWorkDataByKigyoTenpoShiiresaki(vKigyoCode,vTenpoCode,vShiireCd)
    Dim xResult
    Dim xSql

    afExistsWorkDataByKigyoTenpoShiiresaki = False

	xSql = "SELECT 'X' "
	xSql = xSql & " FROM SVO_FC請求書発行2023 WITH(NOLOCK) "
	xSql = xSql & "　WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	xSql = xSql & "    AND 作成日時  = '" & agstrSystemDate & "'"
	xSql = xSql & "    AND 企業CD    = " & vKigyoCode
	xSql = xSql & "    AND 店舗CD    = " & vTenpoCode
	xSql = xSql & "    AND 仕入先CD  = " & vShiireCd

	select case cfGetSearchData(xSql,xResult,False)
	case SQL_NG
	    'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1064)
		Call csOutputLogTxt(err.number, "afExistsWorkDataByKigyoTenpoShiiresaki(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		Exit Function
	case SQL_DATA_NONE
	    'データ無しの場合
		Exit Function
	end select

    afExistsWorkDataByKigyoTenpoShiiresaki = True

End Function

Sub asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)
'************************************************************************
'*  関数名      : Sub asGetShiireShohizeiDenpyo()
'*  機能概要    : 伝票金額、消費税の積み上げ
'*              : 
'************************************************************************
Dim xTempFlg
	If xKubun = 1 Then	'値引
		xTempFlg = -1
	Else
		xTempFlg = 1
	End If

    '伝票
	apKingaku(KEY_DENPYO) = xTempFlg * xZeikomi
	apShohizei(KEY_DENPYO) = xTempFlg * xShohizei
	apZeikomi(KEY_DENPYO) = apKingaku(KEY_DENPYO) + apShohizei(KEY_DENPYO)
	'日付計
	apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
	apShohizei(IRE_HIDUKE) = apShohizei(IRE_HIDUKE) + apShohizei(KEY_DENPYO)
	apZeikomi(IRE_HIDUKE) = apZeikomi(IRE_HIDUKE) + apZeikomi(KEY_DENPYO)
	'仕入先計
	apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
	apShohizei(KEY_SHIIRE) = apShohizei(KEY_SHIIRE) + apShohizei(KEY_DENPYO)
	apZeikomi(KEY_SHIIRE) = apZeikomi(KEY_SHIIRE) + apZeikomi(KEY_DENPYO)
	'店舗計
	apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + apKingaku(KEY_DENPYO)
	apShohizei(IRE_TENPO) = apShohizei(IRE_TENPO) + apShohizei(KEY_DENPYO)
	apZeikomi(IRE_TENPO) = apZeikomi(IRE_TENPO) + apZeikomi(KEY_DENPYO)
End Sub


Sub asGetSeikyuShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei)
'************************************************************************
'*  関数名      : Sub asGetSeikyuShohizeiDenpyo()
'*  機能概要    : 明細金額、請求消費税の積み上げ
'************************************************************************
Dim xTempFlg

	If xKubun = 1 Or xKubun = 3 Then	'値引 or 控除
		xTempFlg = -1
	Else
		xTempFlg = 1
	End If

	apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
	apShohizei(KEY_DENPYO) = xTempFlg * xShohizei
	apZeikomi(KEY_DENPYO) = apKingaku(KEY_DENPYO) + apShohizei(KEY_DENPYO)
	'日付計
	apKingaku(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apKingaku(KEY_DENPYO)
	apShohizei(SEI_HIDUKE) = apShohizei(SEI_HIDUKE) + apShohizei(KEY_DENPYO)
	apZeikomi(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apShohizei(SEI_HIDUKE)
	'店舗計
	apKingaku(SEI_TENPO) = apKingaku(SEI_TENPO) + apKingaku(KEY_DENPYO)
	apShohizei(SEI_TENPO) = apShohizei(SEI_TENPO) + apShohizei(KEY_DENPYO)
	apZeikomi(SEI_TENPO) = apKingaku(SEI_TENPO) + apShohizei(SEI_TENPO)
End Sub

function afBankDataUpdate
'************************************************************************
'*  関数名      : function afBankDataUpdate()
'*  版数        : 001
'*  機能概要    : 銀行情報更新
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont
Dim xTbl()
Dim xIdx
Dim xKouza

	afBankDataUpdate = false
	
On Error Resume Next
	
	xSql = "SELECT FCｵｰﾅｰ企業CD,振込先銀行CD,M_銀行.銀行名,M_銀行支店.支店名,預金種別,口座番号 "
	xSql = xSql & " FROM M_FC管理2023"
	xSql = xSql & " LEFT JOIN M_銀行"
	xSql = xSql & " ON M_FC管理2023.振込先銀行CD = M_銀行.銀行CD"
	xSql = xSql & " LEFT JOIN M_銀行支店"
	xSql = xSql & " ON M_FC管理2023.振込先銀行CD = M_銀行支店.銀行CD"
	xSql = xSql & " AND M_FC管理2023.振込先銀行支店CD = M_銀行支店.銀行支店CD"
	xSql = xSql & " WHERE 企業CD=" & Session("wk_ComCD")
	
	select case cfMkArraySearchData(xSql,xRecCont,xTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1064)
		call csOutputLogTxt(err.number, "afBankDataUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(2004)
		exit function
	end select
	
	for xIdx=0 to UBound(xTbl,2)
	
		if CStr(xTbl(1,xIdx)) <> "0" then
			if CStr(xTbl(4,xIdx)) = "0" then
				xKouza = "（普通）" & xTbl(5,xIdx)
			elseif CStr(xTbl(4,xIdx)) = "1" then
				xKouza = "（当座）" & xTbl(5,xIdx)
			else
				xKouza = xTbl(5,xIdx)
			end if
			

			xSql = "Update SVO_FC請求書発行2023 "
			xSql = xSql & "set 振込先銀行 = '" & xTbl(2,xIdx) & "'" 
			xSql = xSql & ", 振込先支店 = '" & xTbl(3,xIdx) & "'" 
			xSql = xSql & ", 振込口座 = '" & xKouza & "'" 
			xSql = xSql & "where SESSIONID='" & CStr(Session.SessionID) & "'"
			xSql = xSql & "  and 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & "  and 請求先企業CD ='" & xTbl(0,xIdx) & "'"
	
			objConn.EXECUTE xSql
			If err<>0 Then
				asHTMLComment(xSql)
				call asDisplayMsg(1064)
				call csOutputLogTxt(err.number, "afBankDataUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
				exit function
			End If
		end if
		
	next
	
	afBankDataUpdate = true
	
end function
 
Function afGetShiireTaxCalcUnitJudge(xFCZerCd,xSeikyuNo)
'************************************************************************
'*  関数名      : Function afGetShiireTaxCalcUnitJudge()
'*  版数        : 001
'*  引数        : xFCZerCd = FCザーCD、 xSeikyuNo = 請求書番号
'*  戻り値      : 0：仕入分消費税計算単位が請求単位、1：仕入分消費税計算単位が伝票単位
'*  機能概要    : M_FC管理2023．仕入分消費税計算単位が伝票単位であっても実際には伝票単位での出力が
'*              : 不可のパターンがあるため、判定するための機能
'*              : ※請求先企業ごとに全ての仕入先で以下を満たせば、伝票単位での消費税計算が請求処理にて実施されている
'*              : ・M_企業仕入先.消費税計算方法区分＝M_FC管理2023.請求消費税計算方法
'*              : ・M_企業仕入先.消費税計算区分＝1:伝票単位
'*              : ・M_FC管理2023.請求書出力方法＝2:仕入分とその他を分割して出力
'*              : ・M_FC管理2023.仕入分消費税計算単位＝2:伝票単位
'************************************************************************
Dim xSql
Dim xRecCont
Dim xTbl()
	
	xSql = "SELECT"	
	xSql = xSql & " MIN(TMP.伝票単位計算) AS 伝票単位計算"	
    xSql = xSql & " FROM"
    xSql = xSql & " ("
    xSql = xSql & "  SELECT"
    xSql = xSql & "    CASE"
    xSql = xSql & "    WHEN [M_企業仕入先].[消費税計算方法区分] = [M_FC管理2023].[請求消費税計算方法]"
    xSql = xSql & "     AND [M_企業仕入先].[消費税計算区分] = 1"
    xSql = xSql & "     AND [M_FC管理2023].[請求書出力方法] = 2"
    xSql = xSql & "     AND [M_FC管理2023].[仕入分消費税計算単位] = 2"
    xSql = xSql & "    THEN 1  "
    xSql = xSql & "    ELSE 0 "
    xSql = xSql & "    END AS [伝票単位計算]"
    xSql = xSql & "  FROM [O_FC請求書2023] WITH (NOLOCK)"
    xSql = xSql & "  INNER JOIN [M_FC管理2023] WITH (NOLOCK)"
    xSql = xSql & "          ON [M_FC管理2023].[企業CD] = [O_FC請求書2023].[企業CD] "
    xSql = xSql & "          AND [M_FC管理2023].[FCｵｰﾅｰ企業CD] = [O_FC請求書2023].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "  INNER JOIN [M_店舗] WITH (NOLOCK) "
    xSql = xSql & "          ON ("
    xSql = xSql & "              [M_店舗].[FCｻﾞｰ企業CD] = [O_FC請求書2023].[企業CD]  "
    xSql = xSql & "              AND [M_店舗].[企業CD] = [O_FC請求書2023].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "             ) OR ("
    xSql = xSql & "              [M_店舗].[企業CD] =  [O_FC請求書2023].[企業CD]"
    xSql = xSql & "              AND [M_店舗].[FCｵｰﾅｰ企業CD] = [O_FC請求書2023].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "             ) "
    xSql = xSql & "  INNER JOIN [M_店舗仕入先選択] WITH (NOLOCK) "
    xSql = xSql & "          ON [M_店舗仕入先選択].[企業CD] = [M_店舗].[企業CD] "
    xSql = xSql & "         AND [M_店舗仕入先選択].[店舗CD] = [M_店舗].[店舗CD] "
    xSql = xSql & "  INNER JOIN [M_企業仕入先] WITH (NOLOCK) "
    xSql = xSql & "          ON [M_企業仕入先].[企業CD] = [M_店舗仕入先選択].[企業CD] "
    xSql = xSql & "         AND [M_企業仕入先].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD] "
    xSql = xSql & "  WHERE [O_FC請求書2023].[企業CD] = " & xFCZerCd
    xSql = xSql & "    AND [O_FC請求書2023].[請求書番号] = " & xSeikyuNo
    xSql = xSql & "    AND NOT EXISTS ( "
    xSql = xSql & "        SELECT * FROM [M_FC課金対象外仕入先2023] WITH (NOLOCK) "
    xSql = xSql & "        WHERE [M_FC課金対象外仕入先2023].[企業CD] = [O_FC請求書2023].[企業CD]"
    xSql = xSql & "          AND [M_FC課金対象外仕入先2023].[FCｵｰﾅｰ企業CD] = [O_FC請求書2023].[FCｵｰﾅｰ企業CD] "
    xSql = xSql & "          AND [M_FC課金対象外仕入先2023].[仕入先CD] = [M_店舗仕入先選択].[仕入先CD]"
    xSql = xSql & "    )"
    xSql = xSql & " ) AS TMP "

    Select Case cfMkArraySearchData(xSql,xRecCont,xTbl,False)
        Case SQL_NG
		'エラー時の処理
            asHTMLComment(xSql)
            Call asDisplayMsg(1021)
            call csOutputLogTxt(err.number, "afGetShiireTaxCalcUnitJudge(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
            Exit Function
    End Select
    
	afGetShiireTaxCalcUnitJudge = xTbl(0,0)
	
End Function


function afSeikyushoHakkou
'************************************************************************
'*  関数名      : function afSeikyushoHakkou()
'*  版数        : 001
'*  機能概要    : 発行処理
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afSeikyushoHakkou = false
	
On Error Resume Next
	
	if agintHakkoKbn = 1 then
		'再発行時は処理無し
		afSeikyushoHakkou = true
		exit function
	end if
	
	xSql = "UPDATE O_FC請求書2023 SET 発行区分 = 1"
	xSql = xSql & ",ユーザID = '" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付 = '" & agstrSystemDate & "'"
	xSql = xSql & " WHERE O_FC請求書2023.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND (O_FC請求書2023.請求書番号 IN (" & agstrSeikyuNo & "))"
	
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call asDisplayMsg(1080)
		call csOutputLogTxt(err.number, "afSeikyushoHakkou(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
		exit function
	end if
	
	afSeikyushoHakkou = true
	
end function


function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
'************************************************************************
'*  関数名      : afGetRequestInt()
'*  版数        : 001
'*  機能概要    : RequestからのInt値返却
'*  引数        : xRequestKey:キー
'*              : xMinInt:最小値
'*              : xMaxInt:最大値
'*  戻り値      : RequestのInt値
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xInt
	if IsNumeric(Request(xRequestKey)) then
		xInt = CInt(Request(xRequestKey))
		if IsNumeric(Request(xMinInt)) then
			if xInt < xMinInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		if IsNumeric(Request(xMaxInt)) then
			if xInt > xMaxInt then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			end if
		end if
		afGetRequestInt = xInt
	else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	end if
end function

Function afGetMControlData()
'************************************************************************
'*  関数名　　: function afGetMControlData() 
'*  機能概要　: M_ｺﾝﾄﾛｰﾙ情報取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim xSql	'SQL文
Dim xResult	'結果フラグ
Dim xCnt
Dim xTbl()

	afGetMControlData = False
			   
	xSql = ""
    xSql = xSql & " SELECT 軽減税率開始日"
    xSql = xSql & "        ,適格請求書開始日"
    xSql = xSql & "        ,新消費税率"
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK)"
    xSql = xSql & " WHERE ID = 1"
	
    xResult = cfMkArraySearchData(xSql, xCnt, xTbl, false)
	Select Case xResult
        Case SQL_SUCCESS
            apstrStartDateReducedTaxRate = xTbl(0,0) 
            apstrInvoiceStartDate = xTbl(1,0)
            apstrStandardTaxRate = xTbl(2,0)
            
		Case SQL_NG
            Call csOutputLogTxt(err.number, "afGetMControlData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gor015")
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select

	afGetMControlData = True
	
End Function

function afGetSealImpressionPath
'************************************************************************
'*  関数名      : function afGetSealImpressionPath()
'*  機能概要    : 作業ユーザ企業の印影画像のパスを取得
'*  引数        : 無し
'*  戻り値      : ファイルパス（※ファイル無し時は空文字）
'*  備考        :
'*  更新履歴    : Rev 25.7.7 V2A9-1188 FC請求書への印影登録（s-1403） by 戸田
'************************************************************************
Dim fso
Dim kigyoFolderPath
Dim folder
Dim newestDate
Dim sealPath
Dim file
    
    Set fso = Server.CreateObject("Scripting.FileSystemObject")
    kigyoFolderPath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\TMFD50\" & Session("wk_ComCD")
    If fso.FolderExists(kigyoFolderPath) Then
        Set folder = fso.GetFolder(kigyoFolderPath)
        newestDate = #1/1/1900#
        Set sealPath = Nothing 
        For Each file In folder.Files
            If LCase(fso.GetExtensionName(file.Name)) = "png" Then
                If file.DateLastModified > newestDate Then
                    Set sealPath = file
                    newestDate = file.DateLastModified
                End If
            End If
        Next

        If Not sealPath Is Nothing Then
            afGetSealImpressionPath = sealPath
        Else
            afGetSealImpressionPath = ""
        End If
    End If
    Set fso = Nothing
end function

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2023/06/27 Ver 23.6.27 V2A9-72 FC請求の適格請求書対応（s-1017） by 阿部
'************************************************************************
Dim apstrMsg
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script language="javascript">
<!--
	asEnableButtons();
<%
	If agintDenpyoTani <> "" Then
		Response.Write vbTab & "frmPreview.hidDenpyoTani.value = " & agintDenpyoTani
	End If
%>
//-->
</script>
<%
	
	select case apintMsgCd
	case 99
		apstrMsg = "不正データです。"
	case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	case else
		if (apintMsgCd >= 1000 and apintMsgCd < 2000) then
			apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
		elseif  (apintMsgCd >= 2000 and apintMsgCd < 3000) then
			apstrMsg = "検索結果がありませんでした。"
		elseif  (apintMsgCd >= 3000 and apintMsgCd < 4000) then
			apstrMsg = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		elseif  (apintMsgCd >= 4000 and apintMsgCd < 5000) then
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		else
			apstrMsg = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		end if
	end select
	
%>
<body>
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
	<tr>
		<td NOWRAP ALIGN="center">
			<font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
			<br>
			<input type=button value="閉じる" style="WIDTH: 90px" onclick="parent.close()">
		</td>
	</tr>
	</table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End sub


Sub asHTMLComment(xMsg)
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End sub
%>

