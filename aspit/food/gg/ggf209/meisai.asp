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
'*  ファイル名　　: meisai.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/09/13 Ver 001 版数を001とする  by 山村
'*  　　　　　　　: 2005/09/02 Ver 002 レスポンスアップ対応  by toho大森
'*  　　　　　　　: 2005/09/10 Ver 003 レスポンスアップ対応(更新部)  by toho大森
'*  　　　　　　　: 2005/11/07 Ver 004 バグ対応  by toho大森
'* 　             : 2008/07/07 Rev 8.7.7 棚卸単位変換対応、FC統合のためID変更(ggf280→ggf200) by 大庭
'* 　　　　　　　 : 2009/01/21 Rev 9.1.21 複数棚卸単位対応 by 大庭
'*                : 2009/06/05 Rev 9.6.4 分類別棚卸対応 by 大庭
'*                : 2011/09/07 Rev 11.9.7 更新時に棚卸数を取得するよう修正 by 東嶋
'*                : Rev 11.9.8 ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ対応(各関数をcommon_meisai.aspに移動) by 神田
'*				  : Rev 11.12.8 単価洗替え対応 by 酒匂
'*				  : Rev 13.11.6 棚卸実施日のチェック処理対応 by 原田
'*				　: Rev 14.1.20 入力状況チェック機能追加 by 酒匂
'*				　: Rev 14.2.20 入力状況検索機能追加 by 福岡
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
Dim aplngFoodCnt                    '食材単位の件数
Dim apstrDataTbl()                  '検索結果データ
Dim aplngDataCnt                    '検索データ総数
Dim apEditFlg                       '編集フラグ
Dim apstrNow
Dim apstrPrcId						'プロジェクトID
Dim apintTankaTaniKbn            
Dim apintHacchuTaniKbn  
Dim apintChoriTaniKbn
Dim apintTanaTaniKbn
Dim apintBunruiBetsuKbn
Dim apintCdDispKbn
Dim apintTankaKeisanKbn             '単価計算区分（0:最終仕入単価　1:月別総平均単価）

'----------Rev 13.11.6--------------------------------
Dim apintDayKubun                   '棚卸日設定区分
Dim apstrInitDate                   '初期日付
Dim apintSeigyo                     '棚卸制御区分
'-----------------------------------------------------

Dim apCheckUseFlg                   '入力チェック機能を使う：1　使わない：0
Dim apTanaKbn(7)                    '月末棚卸区分,曜日棚卸区分1～7
Dim apCalenderKbn                   '棚卸ｶﾚﾝﾀﾞｰ使用区分
Dim apCntMinyuryoku                 '未入力件数
Dim apCntFuseigou                   '数量不整合件数
Dim apintNyuryokuJokyo
Dim apintMinyuryokuHyouji
' Add -S- Rev 14.2.20
Dim apintFlgSearchWarning           '実績有かつ今棚未入力/前棚+入庫＜今棚/全件 検索フラグ
' Add -E- Rev 14.2.20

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
Const COLIDX_BAIRITSU = 12          '変換倍率
Const COLIDX_HYOJITANKA = 13        '単価（変換後）
Const COLIDX_TANKATANIFLG = 14      '単価単位ﾌﾗｸﾞ
Const COLIDX_TANNICD = 15           '単位CD(変換後）
Const COLIDX_ROWSPAN = 16           '単位数
Const COLIDX_ZAIKOSUFORCHECK = 17        '入力チェック用在庫数
Const COLIDX_TANAOROSHISUFORCHECK = 18   '入力チェック用棚卸数
Const COLIDX_ZENTANASU = 19              '前回棚卸数
Const COLIDX_NYUKOSU = 20                '棚卸後入庫数


	'値取得
	Call asGetParams
	
	'----------Rev 13.11.6--------------------------------
	apstrInitDate = format(Request("selYear") + "/" + Request("selMonth") + "/" + Request("selDay"),"yyyy/mm/dd")
	apintSeigyo   = Request("hidSeigyo")
	'-----------------------------------------------------

%>
<!--#INCLUDE FILE="../ggf209/common_meisai.asp"-->
<%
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
		
		'JavaScript関数呼び出し
		Call asMakeJavaScript()	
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
'*            : Rev 13.11.6 棚卸実施日のチェック処理追加 by 原田
'*			　: Rev 14.2.20 入力状況検索機能追加 by 福岡
'************************************************************************

'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	apstrNow= Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	
''  '情報取得
''  call asGetParams
    
    'マスタデータ取得
	if Not(afGetMst()) then exit sub
	
	'棚卸実施日のチェック---------Rev 13.11.6
	If Not apstrInitDate = "" Then      '--初期日付が空白でない時
        If Trim(Session("ComType")) = CON_TENPO AND apintSeigyo = "1" Then '--店舗ﾛｸﾞｲﾝ時
            If Not (DateCheck()) Then
                apstrErrMsgSub = Cstr(Year(apstrInitDate)) + "年" + Cstr(Month(apstrInitDate)) + "月" + Cstr(Day(apstrInitDate)) + "日"
                asErrorHTML(13)
                Exit Sub
            End If
        End If    
    End If
    
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

    '検索実行時はワーク作成
' Upd -S- Rev 14.2.20
'    if (apintKensakuHoukou = "0") then
    if (apintKensakuHoukou = "0" And apintFlgSearchWarning = "0") then
' Upd -E- Rev 14.2.20
    
		'操作監視履歴(検索開始)
		if PG_KANSHI="ON" then
			call cfSrchWriteLog(false,apstrNow)
		end if

				'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
				'☆☆☆　Satus表示　☆☆☆☆

		'WK作成
	    if afCreateWkData() = false then exit sub
	    
				'☆☆☆　Satus表示　☆☆☆☆
						call csSetPGSTATUS_Bar(1)
				'☆☆☆　Satus表示　☆☆☆☆
				
		'WK(WG_中間棚卸F)作成
	    if afCreateWkData_Chukan() = false then exit sub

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
%>
