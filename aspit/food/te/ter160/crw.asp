<!-- crw.asp -->
<%

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt

'************************************************************************
'*  ファイル名      : crw.asp
'*  機能概要        : レポート表示
'*  備考            :
'*  更新履歴　		: Rev12.7.9 新規作成 by 佐藤
'*          　		: Rev14.10.23 従業員名称取得不具合対応・includeの見直し by 安田
'*                  : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*                  : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*                  : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'*                  : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'*                  : Rev 24.7.2   V2A9-856 iOS17・Android13対応（s-1248） by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>

<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common/cTime.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->


<%
'使用する変数
Dim agstrSessionID				'SESSIONID
Dim agstrSystemDate				'システム日付
Dim agstrSyainCd				'社員ＣＤ	
Dim aglngKigyoCd				'引継企業CD
Dim aglngTenpoCd				'引継店舗CD
Dim aglngBusyoCd				'引継部署CD
Dim agstrNengetuTo				'引継年月To
Dim agstrNengetuFrom			'引継年月From
Dim agstrJyugyoinKbn			'従業員区分(0:社員, 1:PA, 2:全員)
dim agstrSyainNm				'社員名称
Dim aglngTotalData				'検索データ総数
Dim agstrTblData()				'検索データ
Dim agstrResultFlg				'検索結果フラグ

Dim apstrTenpoCd				'セッション店舗CD
Dim apstrKigyoCd				'セッション企業CD
Dim apstrKigyoKbn				'企業区分

'ループ処理用変数
Dim aparrKigyoLoopDataTbl		'企業CDﾙｰﾌﾟの配列
Dim aparrTenpoCSVLoopDataTbl	'企業CDﾙｰﾌﾟで処理対象となる店舗CDCSVの配列
Dim apintKigyoCdLoopCnt			'企業CDﾙｰﾌﾟの件数

Dim aglngSyainCd

Dim apintError					'ｴﾗｰｺｰﾄﾞ
Dim agstrErrMD

'-----追加分-----
Dim apstrKitenbi				'基点日
Dim apstrSyainNm				'社員名
Dim apintShiftMode				'シフトモード(0:PC/通常モード, 1:スマートフォン/通常モード, 2:スマートフォン/従業員固定モード)
Dim apintSearch					'検索条件(0日別, 1:従業員別)
Dim apstrMeisaiData()			'明細表示用取得データ
Dim apintFcKbn					'FC区分
Dim apintFlagManageBusho		'部署管理単位(0:企業単位, 1:店舗単位)
Dim apstrServerName		        'サーバー名

Const P_CON_COL_KIGYONM = 0				'企業名称
Const P_CON_COL_TENPONM = 1				'店舗名称
Const P_CON_COL_BUSHOCD = 2				'部署名称
Const P_CON_COL_BUSHONM = 3				'部署名称
Const P_CON_COL_NENGAPPI = 4			'年月日
Const P_CON_COL_SHAINCD = 5				'社員CD
Const P_CON_COL_SHIMEI = 6				'氏名
Const P_CON_COL_JIKANTAI = 7			'表示時間帯
Const P_CON_COL_SHIFUTO_JIKAN = 8		'ｼﾌﾄ時間
Const P_CON_COL_SHIFUTO_TENPONINZU = 9	'店舗ｼﾌﾄ人数
Const P_CON_COL_SHIFUTO_BUSHONINZU = 10	'部署ｼﾌﾄ人数
Const P_CON_COL_OUENFLG = 11			'応援ﾌﾗｸﾞ
Const P_CON_COL_TIMEDISP = 12			'時間表示方法
Const P_CON_COL_YOUBI_COLOR = 13		'曜日区分
Const P_CON_COL_KYUKEI_KUBUN = 14	    '休憩時間区分

'xMeisaiData参照用
Const P_CON_COL_KYUKEI_JIKANTAI_1 = 14	'休憩時間帯1
Const P_CON_COL_KYUKEI_JIKANTAI_2 = 15	'休憩時間帯2
Const P_CON_COL_KYUKEI_JIKANTAI_3 = 16	'休憩時間帯3

'M_勤怠基本・時間表示方法
Const P_CON_TIMEDISP_10 = 1             '10進表示

'M_勤怠基本・部署管理単位
Const P_CON_BUSHO_MANAGE_FLAG_KIGYO = 0	'企業単位で管理
Const P_CON_BUSHO_MANAGE_FLAG_TENPO = 1	'店舗単位で管理

'休憩時間区分
Const P_CON_KYUKEI_KUBUN_JIKANTAI          = 0	'時間帯
Const P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_1 = 1	'休憩時間帯1
Const P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_2 = 2	'休憩時間帯2
Const P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_3 = 3	'休憩時間帯3

	'メイン
	call asMain
	
	'データベース接続解除
	call cfCloseDatabase


Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*          　: Rev14.10.23 従業員名称取得不具合対応 by 安田
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'************************************************************************

	Dim xIdx				'ﾙｰﾌﾟｶｳﾝﾀ

    'データ取得時アクセスログの出力
    Call csWriteAccessLog("シフト表（２週間表示）")

	apintShiftMode = request("ShiftMode")					'シフトモード

	if (apintShiftMode <> "2") then
		'セッションチェック
		If Not(cfSessionCheck_t) Then
			Exit Sub
		End If

	end if
	
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"

	'データベース接続
	if cfConnectDatabase = false then exit sub
	
	agstrSessionID = Session.SessionID						'SESSIONID
	agstrSystemDate = cfSetDatetime()						'システム日付
	apstrKigyoCd	= Trim(CStr(Session("wk_ComCD")))		'企業CD
	apstrTenpoCd	= Trim(CStr(Session("wk_BrcCD")))		'店舗CD
	apstrKigyoKbn   = Trim(CStr(Session("wk_ComType")))		'企業区分
	
	aglngKigyoCd = Request("selKigyo")						'引継企業CD
	aglngTenpoCd = Request("selTenpo")						'引継店舗CD
	aglngBusyoCd = Request("selBusho")						'引継部署CD
	apintFlagManageBusho = Request("hidFlagManageBusho")	'部署管理単位
    
    If (apintFlagManageBusho = "") Then
        apintFlagManageBusho = 0
    End If
	
	if (apintShiftMode <> "2") then
		apintSearch = request("rdoSearch")					'検索条件
		agstrJyugyoinKbn = Request("rdoJugyoin")			'従業員区分
	else
		apintSearch = 1										'検索条件(従業員固定)
		agstrJyugyoinKbn = 2								'従業員区分(全員固定)
        apintFlagManageBusho = 0
	end if
	
	agstrSyainCd = Request("txtJyugyoin")					'従業員CD
	
	agstrNengetuFrom = Request("YearF") & "/" & Request("MonthF") & "/" & Request("DayF")
	agstrNengetuTo = Format(DateAdd("d", 13, agstrNengetuFrom), "yyyy/mm/dd")

	apstrKitenbi = request("Kitenbi")						'基点日
	
	apintFcKbn = CLng(Right(Session("PROCID"),1))			'FC区分
    apstrServerName = cfGetServerName()


	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
		Call cfSrchWriteLog(false, agstrSystemDate)
	End If
	
	if (apintShiftMode = "0") then
	'PC
		'----------------------------------------------
		'　処理対象企業、店舗の設定
		'----------------------------------------------
		If Not afSetOutputKigyoTenpo() Then
			Exit Sub
		End If
		
		'----------------------------------------------
		'　従業員名を取得
		'----------------------------------------------
		If apintKigyoCdLoopCnt > 0 Then

			'企業指定or店舗指定ありの場合は、従業員名を取得
			if (agstrSyainCd <> "") and (apstrSyainNm = "") then
				if Not (afGetJugyoinNm(aparrKigyoLoopDataTbl)) then exit sub
			end if
		End If
	
	
		'----------------------------------------------
		'　企業毎ループでワーク登録処理実行
		'----------------------------------------------
		'▽▽▽▽ 企業毎ループここから ▽▽▽▽
		For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
				
			'処理対象企業CD、店舗CDのセット
			aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
			aglngTenpoCd = aparrTenpoCSVLoopDataTbl(xIdx)
			
			' ワークテーブル作成処理
			If afCreateWorkTable = False Then
			End If
	
		Next
	
	
		'ワークテーブル更新
		If (afUpdateWkData = False) Then
			Call asErrorHTML(apintError)
			Exit Sub
		End If	
		
		' レポート出力
		IF afReportHTML = false then
			Call asErrorHTML(apintError)
			Exit Sub
		End If		
		
	
	else
	'スマートフォン
	
		if (apintShiftMode <> "2") then
			'----------------------------------------------
			'　処理対象企業、店舗の設定
			'----------------------------------------------
			If Not afSetOutputKigyoTenpo() Then
				Exit Sub
			End If
	
			For xIdx = 0 To (apintKigyoCdLoopCnt - 1)
				'処理対象企業CD、店舗CDのセット
				aglngKigyoCd = aparrKigyoLoopDataTbl(xIdx)
				aglngTenpoCd = aparrTenpoCSVLoopDataTbl(xIdx)
			Next			
		end if
		
		'----------------------------------------------
		'　従業員名を取得
		'----------------------------------------------
		If apintKigyoCdLoopCnt > 0 Then

			'企業指定or店舗指定ありの場合は、従業員名を取得
			if (agstrSyainCd <> "") and (apstrSyainNm = "") then
				if Not (afGetJugyoinNm(aparrKigyoLoopDataTbl)) then exit sub
			end if
		End If
	
		'対象日付を取得
		if (apintSearch = "0") then
		'日別
		
			'対象期間は対象日のみ
			agstrNengetuTo = agstrNengetuFrom
			
		else
		'従業員別
		
			if Not (afGetTaishoDate()) then exit sub
		
		end if
	
		' ワークテーブル作成処理
		If Not (afCreateWorkTable_S()) Then exit sub
	
		'明細SQL作成 & 実行
		if Not (afCreateSQL) then exit sub
	
		if (apintSearch = "0") then
		'日別
			'明細作成
			Call asMakeMeisaiHTML_H()
		
		else
		'従業員別
			Call asMakeMeisaiHTML_J()
		
		end if
	end if
	
    'データ取得成功時アクセスログの出力
    Call csWriteAccessLogSuccess("シフト表（２週間表示）")

end sub
%>
<%
Function afGetJugyoinNm(ByVal pKigyoCd)
'************************************************************************
'*  関数名　　: Function afGetJugyoinNm() 
'*  版数　　　: 001
'*  機能概要　: 従業員名取得
'*  引数　　　: pKigyoCd:企業CD
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*          　: Rev14.10.23 従業員名称取得不具合対応 by 安田
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
Dim xSql
Dim xIdx
Dim xArrData()
Dim xArrCnt

	afGetJugyoinNm = False
	
	'M_社員ﾏｽﾀ取得
    xSql = "SELECT 氏名 FROM M_社員 WITH(NOLOCK) "
    xSql = xSql & " WHERE 表示用社員CD = " & agstrSyainCd
    xSql = xSql & " AND 企業CD IN( " 
      For xIdx = 0 To Ubound(pKigyoCd)
          If xIdx <> 0 Then xSql = xSql & " , "
          xSql = xSql & pKigyoCd(xIdx)
       Next
   	xSql = xSql & " ) "

	Select Case cfMkArraySearchData(xSql, xArrCnt, xArrData, false)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetJugyoinNm(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
		
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	End Select		

	'企業指定or店舗指定ありの場合は、従業員名を検索画面に表示する
	if (Request("selKigyo") <> "0") or (Request("selTenpo") <> "0") then
			
		if (agstrSyainCd <> "") and (apstrSyainNm = "") then
			apstrSyainNm = xArrData(0,0)
		end if
	end if
%>
<html>

<body>
<script language="javascript">
<!--
    $("#idJyugyoinName").text('<%= apstrSyainNm %>');
    //-->
</script>
</body>
</html>

<%	
	
	afGetJugyoinNm = True
	
End Function
%>
<%
Function afGetTaishoDate()
'************************************************************************
'*  関数名　　: Function afGetTaishoDate() 
'*  版数　　　: 001
'*  機能概要　: スマートフォン版：表示期間の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
Dim xSql

Dim xArrData()
Dim xArrCnt
Dim xWeekday
Dim xIdx
Dim xDate
Dim xAddDate


	afGetTaishoDate = False
	

	xSql = "select 申請期間区分,週初曜日 "
	xSql = xSql & " from VM_店舗別勤怠設定 "
	
	'where条件
	'企業CD
	xSql = xSql & " where 企業CD = " & aglngKigyoCd

	'店舗CD
	xSql = xSql & " and 店舗CD = " & aglngTenpoCd
		
	
	Select Case cfMkArraySearchData(xSql, xArrCnt, xArrData, false)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetTaishoDate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
		
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	End Select		
		
	'申請期間区分
	if (xArrData(0,0) = "0") then
	'申請期間区分：設定なし
	
		'対象期間は対象日のみ
		agstrNengetuTo = agstrNengetuFrom
		
	else
		
		'開始日取得
		if (CLng(Weekday(agstrNengetuFrom) - 1) <> CLng(xArrData(1,0))) then
		
			'対象日に最も近い過去の週初曜日を基点として取得する
			for xIdx = 1 to 7
			
				xDate = dateadd("d", -(xIdx), agstrNengetuFrom)
				
				if (CLng(Weekday(xDate) - 1) = CLng(xArrData(1,0))) then
					agstrNengetuFrom = xDate
					Exit for
				end if			
			next
		
		end if
		
		'申請期間区分
		select case CLng(xArrData(0,0))
		
		case 1
		'1週間
			agstrNengetuTo = dateadd("d", 6, agstrNengetuFrom)
			
		case 2
		'2週間
			agstrNengetuTo = dateadd("d", 13, agstrNengetuFrom)
		
		case 3
		'一ヶ月間
			agstrNengetuTo = dateadd("d",-1,dateadd("m", 1, agstrNengetuFrom))
			
		end select		
	end if
	
	
	afGetTaishoDate = True
	
End Function
%>
<%
Function afSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Function afSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xintTempCnt
	Dim xarrTempTbl()
	
On Error Resume Next
	
	afSetOutputKigyoTenpo = False
	

	'全店舗を取得してセットする
	xSql = cfGetSelectedTenpoSubQuery(Right(Trim(CStr(SESSION("PROCID"))), 1), apstrKigyoCd, Session("LogonId"), 9, apstrKitenbi, aglngKigyoCd, aglngTenpoCd)
	
	agstrResultFlg = cfMkArraySearchData(xSql, xintTempCnt, xarrTempTbl, false)
	
	select case agstrResultFlg	
	case SQL_DATA_NONE
		'該当データ無し時
		call asErrorHTML(SQL_DATA_NONE)
		exit function
	case SQL_NG
		'エラー時
		call csOutputLogTxt(err.number, "afSetOutputKigyoTenpo(crw.asp):" & err.Description & "【SQL】" & apstrSQL, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	end select	
	
	
	'取得データを企業別に分類しながら配列にセット
	apintKigyoCdLoopCnt = 0
	
	For xIdx = 0 To (xintTempCnt - 1)
		If xIdx = 0 Then
			'初回時、データセット
			Redim aparrKigyoLoopDataTbl(0)
			Redim aparrTenpoCSVLoopDataTbl(0)
			apintKigyoCdLoopCnt = 1
			aparrKigyoLoopDataTbl(0)    = Trim(CStr(xarrTempTbl(0, 0)))
			aparrTenpoCSVLoopDataTbl(0) = Trim(CStr(xarrTempTbl(1, 0)))
		Else
			'２回目以降、企業ブレイクを監視
			If Trim(CStr(xarrTempTbl(0, xIdx - 1))) <> Trim(CStr(xarrTempTbl(0, xIdx))) Then
				'企業か業態のブレイク時、新たな配列を確保
				Redim Preserve aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)
				Redim Preserve aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt)
				aparrKigyoLoopDataTbl(apintKigyoCdLoopCnt)    = Trim(CStr(xarrTempTbl(0, xIdx)))
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt) = Trim(CStr(xarrTempTbl(1, xIdx)))
				apintKigyoCdLoopCnt = apintKigyoCdLoopCnt + 1
			Else
				'同一企業の場合、店舗CDを追加
				aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) = aparrTenpoCSVLoopDataTbl(apintKigyoCdLoopCnt - 1) & "," & Trim(CStr(xarrTempTbl(1, xIdx)))
			End If
		End If
	Next
	
	afSetOutputKigyoTenpo = True
	
End Function
%>

<%
Function afCreateWorkTable()
'************************************************************************
'*  関数名　　: Function afCreateWorkTable() 
'*  版数　　　: 001
'*  機能概要　: シフト表出力データをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'************************************************************************
	Dim xSql
	Dim xHaichiTbl()
	Dim xHaichiCnt
	Dim xErrNumber
	Dim xErrDescription

	afCreateWorkTable = False

	' E_勤怠Fから対象となる従業員データをワークテーブルに登録
	If afInsertBase = False Then
		Exit Function
	End If
	' E_勤怠Fからシフト作成されているデータをワークテーブルに登録
	If afUpdateShiftData = False Then
		Exit Function
	End If

	' 必要人数をワークテーブルに登録
	If afUpdateNinzu = False Then
		Exit Function
	End If

	afCreateWorkTable = True
	
End Function
%>

<%
Function afInsertBase()
'************************************************************************
'*  関数名　　: Function afInsertBase() 
'*  版数　　　: 001
'*  機能概要　: E_勤怠Fから指定検索条件に合致するデータをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
	Dim xSql
	Dim xWhere
	Dim xErrNumber
	Dim xErrDescription

	afInsertBase = False
On Error Resume Next

	xWhere = xWhere & " where 人員配置.企業CD = " & aglngKigyoCd
	
	If aglngTenpoCd <> "" Then
		xWhere = xWhere & " and 人員配置.店舗CD in (" & aglngTenpoCd & ")"
	End If
	
	If aglngBusyoCd <> "0" Then
		xWhere = xWhere & " and RIGHT('00000000' + CAST(人員配置.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(人員配置.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
	
	If agstrSyainCd <> "" Then
		xWhere = xWhere & " and M_社員.表示用社員CD = " & agstrSyainCd
	End If
	
	xWhere = xWhere & " 	and 人員配置.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
	
	Select Case agstrJyugyoinKbn
	Case 0
		' 社員の場合
		xWhere = xWhere & " and M_社員.社員区分 = 0 "
	Case 1
		' PAの場合
		xWhere = xWhere & " and M_社員.社員区分 <> 0 "
	End Select
	
	

	' 対象期間内の人員配置されているデータからワークテーブルにデータ登録
	xSql = " insert into SVE_ｼﾌﾄ表15日 ( "
	xSql = xSql & " 作成日時, SESSIONID, サーバー名, 企業CD, 企業名称L, 年月日, ｼﾌﾄ作成日時, 店舗ﾌﾗｸﾞ, 店舗CD, 店舗名称, 部署CD, 部署名称, 社員CD, 氏名, 表示用社員CD "
	xSql = xSql & " ) "
	xSql = xSql & " select "
	xSql = xSql & " 	'" & agstrSystemDate & "' as 作成日時, '" & agstrSessionID & "' as SESSIONID, '" & apstrServerName & "' as サーバー名,"
	xSql = xSql & " 	人員配置.企業CD, M_企業.企業略称, "
	xSql = xSql & " 	'" & agstrNengetuFrom & "', W_ｼﾌﾄ作成日付.ｼﾌﾄ作成日付, "
	
	If aglngBusyoCd = "0" Then
		xSql = xSql & " 1,"
	Else
		xSql = xSql & " 0,"
	End if
	
	xSql = xSql & " 	人員配置.店舗CD, M_店舗.店舗名称, "
	xSql = xSql & " 	人員配置.部署CD, M_部署.部署名称, "
	xSql = xSql & " 	人員配置.社員CD, M_社員.氏名, M_社員.表示用社員CD "

	xSql = xSql & " from E_勤怠F 人員配置 with(nolock) "

	xSql = xSql & " left join M_企業 with(nolock) on "
	xSql = xSql & " 	人員配置.企業CD = M_企業.企業CD "
	xSql = xSql & " left join M_店舗 with(nolock) on "
	xSql = xSql & " 	人員配置.企業CD = M_店舗.企業CD and 人員配置.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " left join M_部署 with(nolock) on "
	xSql = xSql & " 	人員配置.企業CD = M_部署.企業CD and 人員配置.部署CD = M_部署.部署CD "
	xSql = xSql & " left join M_社員 with(nolock) on  "
	xSql = xSql & " 	人員配置.企業CD = M_社員.企業CD and 人員配置.社員CD = M_社員.社員CD "

	xSql = xSql & " left join ( "
	xSql = xSql & " 	select 人員配置.企業CD,人員配置.店舗CD,max(人員配置.更新日付) as シフト作成日付 "
	xSql = xSql & " 	from E_勤怠F 人員配置 with(nolock) left join M_社員 with(nolock) on "
	xSql = xSql & " 		人員配置.企業CD = M_社員.企業CD and 人員配置.社員CD = M_社員.社員CD " & xWhere
	xSql = xSql & " 	group by 人員配置.企業CD,人員配置.店舗CD "
	xSql = xSql & " ) W_シフト作成日付 on "
	xSql = xSql & " 	人員配置.企業CD = W_シフト作成日付.企業CD AND 人員配置.店舗CD = W_シフト作成日付.店舗CD "
	
	xSql = xSql & " left join VM_勤怠基本勤務区分設定 with(nolock) on  "
	xSql = xSql & " 	人員配置.企業CD = VM_勤怠基本勤務区分設定.企業CD and 人員配置.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & " 	and 人員配置.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	
	xSql = xSql & xWhere
	xSql = xSql & " and VM_勤怠基本勤務区分設定.種別 = 0 "
	
	xSql = xSql & " group by "
	xSql = xSql & " 	人員配置.企業CD, M_企業.企業略称, "
	xSql = xSql & " 	W_ｼﾌﾄ作成日付.ｼﾌﾄ作成日付, "
	xSql = xSql & " 	人員配置.店舗CD, M_店舗.店舗名称, "
	xSql = xSql & " 	人員配置.部署CD, M_部署.部署名称, "
	xSql = xSql & " 	人員配置.社員CD, M_社員.氏名, M_社員.表示用社員CD "

	objConn.Execute xSql

	If xErrNumber <> 0 Then
		Call csOutputLogTxt(Err.Number, "afInsertBase(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If

	afInsertBase = True
	
End Function
%>

<%
Function afUpdateShiftData()
'************************************************************************
'*  関数名　　: Function afUpdateShiftData() 
'*  版数　　　: 001
'*  機能概要　: E_勤怠Fからシフトされているデータをワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
On Error Resume Next
	Dim xSql
	Dim xSyainTbl()
	Dim xSyainCnt
	Dim xShiftTbl()
	Dim xShiftCnt
	Dim xShiftTimeTotal
	Dim xShiftDateTotal
	Dim xIdx
	Dim xJdx
	Dim xErrNumber
	Dim xErrDescription

	Dim xFrom
	Dim xTo
	Dim xTime

	afUpdateShiftData = False

	' ワークテーブルに登録されているレコードを取得
	xSql = "select SESSIONID, 作成日時, 企業CD, 店舗CD, 部署CD, 社員CD, 年月日 "
	xSql = xSql & " from SVE_ｼﾌﾄ表15日　with(nolock) "
	xSql = xSql & " where 作成日時 = '" & agstrSystemDate & "' "
	xSql = xSql & " and  SESSIONID = '" & agstrSessionID & "' "
	xSql = xSql & " and サーバー名 = '" & apstrServerName & "' "
	xSql = xSql & " order by 社員CD, 店舗CD, 部署CD "

	Select Case cfMkArraySearchData(xSql, xSyainCnt, xSyainTbl, false)
	Case SQL_SUCCESS
	Case SQL_DATA_NONE
		Exit Function
	Case Else
		Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End Select


	' 取得した1レコードずつシフト情報を取得してワークテーブルに更新
	For xIdx = 0 To xSyainCnt - 1
		' E_人員配置Fからシフト表出力対象の従業員のデータを取得 
		xSql = "select E_勤怠F.年月日, E_勤怠F.出勤時間 + '-' + E_勤怠F.退勤時間, E_勤怠F.実労働時間 "
		xSql = xSql & " from E_勤怠F "
		
		xSql = xSql & " left join VM_勤怠基本勤務区分設定 on  "
		xSql = xSql & " 	E_勤怠F.企業CD = VM_勤怠基本勤務区分設定.企業CD and E_勤怠F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
		xSql = xSql & " 	and E_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	
		xSql = xSql & " where E_勤怠F.企業CD = " & xSyainTbl(2, xIdx)
		xSql = xSql & " and E_勤怠F.店舗CD = " & xSyainTbl(3, xIdx)
		xSql = xSql & " and E_勤怠F.部署CD = " & xSyainTbl(4, xIdx)
		xSql = xSql & " and E_勤怠F.社員CD = " & xSyainTbl(5, xIdx)
		xSql = xSql & " and E_勤怠F.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
		xSql = xSql & " and VM_勤怠基本勤務区分設定.種別 = 0 "
		xSql = xSql & " order by E_勤怠F.年月日 "

		Select Case cfMkArraySearchData(xSql, xShiftCnt, xShiftTbl, false)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		End Select 

		' エラーデータが1件でもある場合はワーク更新は行わない
		xShiftTimeTotal = 0
		xShiftDateTotal = 0

		xSql = "update SVE_ｼﾌﾄ表15日 set "
		For xJdx = 0 To xShiftCnt - 1
			If xJdx > 0 Then
				xSql = xSql & ", "
			End If
			
			' 取得した情報でワークテーブルを更新するクエリを作成
			xSql = xSql & " 時間帯" & DateDiff("d", agstrNengetuFrom, xShiftTbl(0, xJdx)) + 1
			xSql = xSql & " = '" & xShiftTbl(1, xJdx) & "' "
	
			xSql = xSql & ", ｼﾌﾄ時間" & DateDiff("d", agstrNengetuFrom, xShiftTbl(0, xJdx)) + 1
			xSql = xSql & " = " & CCur(xShiftTbl(2, xJdx)) 

			' ｼﾌﾄ時間を合計
			xShiftTimeTotal = xShiftTimeTotal + CCur(xShiftTbl(2, xJdx))
			
			' ｼﾌﾄ日数をインクリメント
			xShiftDateTotal = xShiftDateTotal + 1
			
		Next
		
		xSql = xSql & ", ｼﾌﾄ時間 = " & xShiftTimeTotal
		xSql = xSql & ", ｼﾌﾄ日数 = " & xShiftDateTotal
		xSql = xSql & " where 企業CD = " & xSyainTbl(2, xIdx)
		xSql = xSql & " and 店舗CD = " & xSyainTbl(3, xIdx)
		xSql = xSql & " and 部署CD = " & xSyainTbl(4, xIdx)
		xSql = xSql & " and 社員CD = " & xSyainTbl(5, xIdx)
	    xSql = xSql & " and 作成日時 = '" & xSyainTbl(1, xIdx) & "' "
	    xSql = xSql & " and SESSIONID = '" & xSyainTbl(0, xIdx) & "' "
	    xSql = xSql & " and サーバー名 = '" & apstrServerName & "' "

		objConn.Execute xSql
		
		If xErrNumber <> 0 Then
			Call csOutputLogTxt(err.number, "afUpdateShiftData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asErrorHTML(SQL_NG)
			Exit Function
		End If
	Next

	afUpdateShiftData = True
	Exit Function
End Function
%>
<%
Function afUpdateNinzu()
'************************************************************************
'*  関数名　　: Function afUpdateNinzu() 
'*  版数　　　: 001
'*  機能概要　: 必要人数をワークテーブルに登録
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
	Dim xSql
	Dim xSubSql
	Dim xNinzuTbl()
	Dim xNinzuCnt
	Dim xIdx
	Dim xJdx
	Dim xBreakKey
	Dim xTempKey
	Dim xCurrentDate
	Dim xErrNumber
	Dim xErrDescription
	Dim xCount

	afUpdateNinzu = False
	
	' 必要人数を取得
	xSql = " select E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD "
	xSql = xSql & ", E_日別時間別人員F.年月日, sum(E_日別時間別人員F.人数) "
	xSql = xSql & ", M_企業.企業略称, M_店舗.店舗名称, M_部署.部署名称 "
	xSql = xSql & " from E_日別時間別人員F with(nolock) "
	xSql = xSql & " inner join ( "
	xSql = xSql & " 	select 企業CD, 店舗CD, 部署CD from SVE_ｼﾌﾄ表15日 with(nolock) "
	xSql = xSql & " 	where 作成日時 = '" & agstrSystemDate & "' and SESSIONID = '" & agstrSessionID & "' and サーバー名 = '" & apstrServerName & "' "
	xSql = xSql & " 	group by 企業CD, 店舗CD, 部署CD "
	xSql = xSql & " ) as SVE_ｼﾌﾄ表15日 on "
	xSql = xSql & " 	E_日別時間別人員F.企業CD = SVE_ｼﾌﾄ表15日.企業CD and E_日別時間別人員F.店舗CD = SVE_ｼﾌﾄ表15日.店舗CD "
	xSql = xSql & " 	and E_日別時間別人員F.部署CD = SVE_ｼﾌﾄ表15日.部署CD "
	xSql = xSql & " left join M_企業 with(nolock) "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_企業.企業CD "
	xSql = xSql & " left join M_店舗 with(nolock) "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_店舗.企業CD "
	xSql = xSql & " and E_日別時間別人員F.店舗CD = M_店舗.店舗CD "
	xSql = xSql & " left join M_部署 with(nolock) "
	xSql = xSql & " on E_日別時間別人員F.企業CD = M_部署.企業CD "
	xSql = xSql & " and E_日別時間別人員F.部署CD = M_部署.部署CD "
	xSql = xSql & " where E_日別時間別人員F.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
	xSql = xSql & " and E_日別時間別人員F.時間 = 99 and E_日別時間別人員F.分 = 99 "
	xSql = xSql & " group by E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD , E_日別時間別人員F.年月日 "
	xSql = xSql & " ,M_企業.企業略称, M_店舗.店舗名称, M_部署.部署名称 "
	xSql = xSql & " order by E_日別時間別人員F.企業CD, E_日別時間別人員F.店舗CD, E_日別時間別人員F.部署CD , E_日別時間別人員F.年月日 "

	Select Case cfMkArraySearchData(xSql, xNinzuCnt, xNinzuTbl, false)
	Case SQL_SUCCESS
		xBreakKey = ""
		xCount = 0
		For xIdx = 0 To xNinzuCnt - 1
			' ブレークキーを設定 (企業CD + 店舗CD + 部署CD)
			xTempKey = Right("00000000" & xNinzuTbl(0, xIdx), 8) & Right("0000" & xNinzuTbl(1, xIdx), 4) & Right("0000" & xNinzuTbl(2, xIdx), 4)

			xSubSql = ""
			' 基点日を判定用に設定
			xCurrentDate = agstrNengetuFrom
			For xJdx = 0 + xCount To 13 + xCount
				If xCurrentDate = xNinzuTbl(3, xIdx) Then
					if xSubSql = "" then
						xSubSql = xSubSql & "必要人数" & (xJdx + 1 - xCount) & "=" & xNinzuTbl(4, xIdx) & " "
					else
						xSubSql = xSubSql & ",必要人数" & (xJdx + 1 - xCount) & "=" & xNinzuTbl(4, xIdx) & " "
					end if
				End If
				' 翌日を設定
				xCurrentDate = Format(DateAdd("d", 1, xCurrentDate), "yyyy/mm/dd")
			Next
					
			xSql = " update SVE_ｼﾌﾄ表15日 set "
			xSql = xSql & xSubSql
			xSql = xSql & " WHERE 作成日時 = '" & agstrSystemdate & "'"
			xSql = xSql & " and SESSIONID = '" & agstrSessionID & "'"
 			xSql = xSql & " and サーバー名 = '" & apstrServerName & "' "
			xSql = xSql & " and 企業CD = " & xNinzuTbl(0, xIdx)
			xSql = xSql & " and 店舗CD = " & xNinzuTbl(1, xIdx)
			xSql = xSql & " and 部署CD = " & xNinzuTbl(2, xIdx)

			objConn.Execute xSql

			If xErrNumber <> 0 Then
				Call csOutputLogTxt(err.number, "afUpdateNinzu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
				Call asErrorHTML(SQL_NG)
				Exit Function
			End If

		Next

	Case SQL_DATA_NONE
	Case Else
		Call csOutputLogTxt(err.number, "afUpdateNinzu(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End Select

	afUpdateNinzu = True
	Exit Function
End Function
%>
<%
Function afCreateWorkTable_S()
'************************************************************************
'*  関数名　　: Function afCreateWorkTable_S() 
'*  版数　　　: 001
'*  機能概要　: シフト表出力データをワークテーブルに登録(スマートフォン用)
'*  引数　　　: 無し
'*  戻り値　　: True:正常, False:異常
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
On Error Resume Next
	Dim xSql

	afCreateWorkTable_S = False
	
	' 対象期間内の人員配置されているデータからワークテーブルにデータ登録
	xSql = " INSERT INTO SVE_ｼﾌﾄ表 "
	xSql = xSql & "  ( 作成日時 "
	xSql = xSql & "           , SESSIONID "
	xSql = xSql & "           , サーバー名 "
	xSql = xSql & "           , 企業CD "
	xSql = xSql & "           , 企業名称 "
	xSql = xSql & "           , 店舗CD "
	xSql = xSql & "           , 店舗名称 "
	xSql = xSql & "           , 部署CD "
	xSql = xSql & "           , 部署名称 "
	xSql = xSql & "           , 年月日 "
	xSql = xSql & "           , 社員CD "
	xSql = xSql & "           , 氏名 "
	xSql = xSql & "           , 時間帯 "
    xSql = xSql & "           , 休憩時間帯1 "
    xSql = xSql & "           , 休憩時間帯2 "
    xSql = xSql & "           , 休憩時間帯3 "
	xSql = xSql & "           , ｼﾌﾄ時間 "
	xSql = xSql & "           , 店舗ｼﾌﾄ人数計 "
	xSql = xSql & "           , 部署ｼﾌﾄ人数計 "
	xSql = xSql & "           ,応援ﾌﾗｸﾞ  "
	xSql = xSql & "           ,表示用社員CD "
	xSql = xSql & " ) "
	xSql = xSql & " SELECT '" & agstrSystemDate & "' "
	xSql = xSql & "      , '" & agstrSessionID & "' "
	xSql = xSql & "      , '" & apstrServerName & "' "
	xSql = xSql & "      , 人員配置F.企業CD "
	xSql = xSql & "      , M_企業.企業略称 "
	xSql = xSql & "      , 人員配置F.店舗CD "
	xSql = xSql & "      , M_店舗.店舗名称 "
	xSql = xSql & "      , 人員配置F.部署CD "
	xSql = xSql & "      , M_部署.部署名称 "
	xSql = xSql & "      , 人員配置F.年月日 "
	xSql = xSql & "      , 人員配置F.社員CD "
	xSql = xSql & "      , M_社員.氏名 "
	xSql = xSql & "      , 人員配置F.出勤時間 + '-' + 人員配置F.退勤時間 "
    xSql = xSql & "      , CASE WHEN 人員配置F.休憩1開始時間 <> '' Then 人員配置F.休憩1開始時間 + '-' + 人員配置F.休憩1終了時間 ELSE '' END AS 休憩時間帯1 "
    xSql = xSql & "      , CASE WHEN 人員配置F.休憩2開始時間 <> '' Then 人員配置F.休憩2開始時間 + '-' + 人員配置F.休憩2終了時間 ELSE '' END AS 休憩時間帯2 "
    xSql = xSql & "      , CASE WHEN 人員配置F.休憩3開始時間 <> '' Then 人員配置F.休憩3開始時間 + '-' + 人員配置F.休憩3終了時間 ELSE '' END AS 休憩時間帯3 "
    xSql = xSql & "      , ISNULL(ｼﾌﾄ時間,0) "
	xSql = xSql & "      , ISNULL(店舗ｼﾌﾄ人数,0) "
	xSql = xSql & "      , ISNULL(部署ｼﾌﾄ人数,0) "
	xSql = xSql & "      , 応援ﾌﾗｸﾞ "
	xSql = xSql & "      , M_社員.表示用社員CD "

	xSql = xSql & " FROM ( "
	'【E_勤怠F】
	xSql = xSql & "	SELECT E_勤怠F.企業CD, E_勤怠F.社員CD, E_勤怠F.年月日, E_勤怠F.店舗CD, E_勤怠F.部署CD"
	xSql = xSql & "	     , E_勤怠F.出勤時間, E_勤怠F.退勤時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩1開始時間 ELSE '' END AS 休憩1開始時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩1終了時間 ELSE '' END AS 休憩1終了時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩2開始時間 ELSE '' END AS 休憩2開始時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩2終了時間 ELSE '' END AS 休憩2終了時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩3開始時間 ELSE '' END AS 休憩3開始時間 "
    xSql = xSql & "	     , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & "          AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
    xSql = xSql & "	            THEN E_勤怠F.休憩3終了時間 ELSE '' END AS 休憩3終了時間 "
    If apintSearch = "0" Then
	    xSql = xSql & "	 , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd & " THEN 実労働時間 - ISNULL(応援時間,0) ELSE ISNULL(応援時間,0) END AS ｼﾌﾄ時間 "
    Else
	    xSql = xSql & "	 , CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd & " THEN 実労働時間                      ELSE ISNULL(応援時間,0) END AS ｼﾌﾄ時間 "
    End If
	xSql = xSql & "	     , 0 AS 応援ﾌﾗｸﾞ "
    If (apintSearch = "0") Then
    '日別のみ
        xSql = xSql & "	     , ISNULL(応援時間, 0) AS 応援時間 "
    Else
    '従業員別のみ
        xSql = xSql & "	     , E_勤怠F.店舗CD AS 所属店舗CD "
    End If
	xSql = xSql & "   FROM E_勤怠F WITH(NOLOCK) "
	xSql = xSql & "   LEFT JOIN VM_勤怠基本勤務区分設定 WITH(NOLOCK) "
	xSql = xSql & "     ON  E_勤怠F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "    AND E_勤怠F.店舗CD = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "    AND E_勤怠F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "   LEFT JOIN M_社員 WITH(NOLOCK) "
    xSql = xSql & "     ON E_勤怠F.企業CD = M_社員.企業CD "
	xSql = xSql & "    AND E_勤怠F.社員CD = M_社員.社員CD "
	if (apintSearch = "0") then
	'日別のみ
		xSql = xSql & " INNER JOIN ( "
		xSql = xSql & "       SELECT 企業CD,店舗CD,部署CD,年月日,社員CD,勤務区分 "
		xSql = xSql & "         FROM E_人員配置F WITH(NOLOCK) "
		xSql = xSql & "        GROUP BY 企業CD,店舗CD,部署CD,年月日,社員CD,勤務区分 "
		xSql = xSql & "            ) E_人員配置F "
		xSql = xSql & "    ON E_勤怠F.企業CD = E_人員配置F.企業CD "
		xSql = xSql & "   AND E_勤怠F.店舗CD = E_人員配置F.店舗CD "
		xSql = xSql & "   AND E_勤怠F.部署CD = E_人員配置F.部署CD "
		xSql = xSql & "   AND E_勤怠F.年月日 = E_人員配置F.年月日 "
		xSql = xSql & "   AND E_勤怠F.社員CD = E_人員配置F.社員CD "
		xSql = xSql & "   AND E_勤怠F.勤務区分 = E_人員配置F.勤務区分 "
    	xSql = xSql & " LEFT JOIN ( "
    	xSql = xSql & "       SELECT 企業CD,年月日,社員CD,SUM(実労働時間) AS 応援時間 "
		xSql = xSql & "         FROM E_応援F WITH(NOLOCK) "
		xSql = xSql & "        GROUP BY 企業CD,年月日,社員CD "
		xSql = xSql & "            ) 応援F "
		xSql = xSql & "    ON E_勤怠F.企業CD = 応援F.企業CD "
        xSql = xSql & "   AND E_勤怠F.年月日 = 応援F.年月日 "
		xSql = xSql & "   AND E_勤怠F.社員CD = 応援F.社員CD "
    elseif (apintSearch = "1") then
    '従業員別のみ
        xSql = xSql & " LEFT JOIN ( "
		xSql = xSql & "       SELECT E_応援F.企業CD,E_応援F.年月日,E_応援F.社員CD,E_応援F.店舗CD,SUM(E_応援F.実労働時間) AS 応援時間 "
		xSql = xSql & "         FROM E_応援F WITH(NOLOCK) "
		xSql = xSql & "         LEFT JOIN M_社員 WITH(NOLOCK) "
		xSql = xSql & "           ON E_応援F.企業CD = M_社員.企業CD "
		xSql = xSql & "          AND E_応援F.社員CD = M_社員.社員CD "
	    xSql = xSql & "        WHERE E_応援F.企業CD = " & aglngKigyoCd
        xSql = xSql & "          AND E_応援F.店舗CD = " & aglngTenpoCd
	    If aglngBusyoCd <> "0" Then
    	    xSql = xSql & "      AND RIGHT('00000000' + CAST(E_応援F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_応援F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	    End If
	    If agstrSyainCd <> "" Then
		    xSql = xSql & "      AND M_社員.表示用社員CD = " & agstrSyainCd
	    End If
	    xSql = xSql & "          AND E_応援F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
		xSql = xSql & "     GROUP BY E_応援F.企業CD,E_応援F.年月日,E_応援F.社員CD,E_応援F.店舗CD "
		xSql = xSql & "            ) 応援F "
		xSql = xSql & "    ON E_勤怠F.企業CD = 応援F.企業CD "
		xSql = xSql & "   AND E_勤怠F.年月日 = 応援F.年月日 "
		xSql = xSql & "   AND E_勤怠F.社員CD = 応援F.社員CD "

	end if
	xSql = xSql & "  WHERE E_勤怠F.企業CD = " & aglngKigyoCd
	If aglngTenpoCd <> "" Then
        If apintSearch = "0" Then
        '日別のみ
            xSql = xSql & " AND E_勤怠F.店舗CD = " & aglngTenpoCd
        Else
        '従業員別のみ
            xSql = xSql & " AND ISNULL(応援F.店舗CD,0) = CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd & " THEN ISNULL(応援F.店舗CD,0) ELSE " & aglngTenpoCd & " END "
        End If
	End If
	If aglngBusyoCd <> "0" Then
    	xSql = xSql & " AND ( RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	    if (apintSearch = "1") then
	    '従業員別のみ
    	    xSql = xSql & "       OR EXISTS ("
    	    xSql = xSql & "              SELECT 'X' FROM E_応援F WITH(NOLOCK) "
    	    xSql = xSql & "               WHERE E_勤怠F.企業CD = E_応援F.企業CD "
    	    xSql = xSql & "                 AND E_勤怠F.社員CD = E_応援F.社員CD "
    	    xSql = xSql & "                 AND E_勤怠F.年月日 = E_応援F.年月日 "
            xSql = xSql & "                 AND ISNULL(応援F.店舗CD,0) = CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd & " THEN ISNULL(応援F.店舗CD,0) ELSE " & aglngTenpoCd & " END "
    	    xSql = xSql & "                 AND RIGHT('00000000' + CAST(E_応援F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_応援F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
    	    xSql = xSql & "          )"
        End If
    	xSql = xSql & "     )"
	End If
	If agstrSyainCd <> "" Then
		xSql = xSql & " AND M_社員.表示用社員CD = " & agstrSyainCd
	End If
	xSql = xSql & "    AND E_勤怠F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	xSql = xSql & "    AND VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "	UNION ALL "
	'【E_応援F】
	xSql = xSql & "	SELECT E_応援F.企業CD, E_応援F.社員CD, E_応援F.年月日, E_応援F.店舗CD, E_応援F.部署CD "
	xSql = xSql & "	     , E_応援F.応援開始時間, E_応援F.応援終了時間 "
    xSql = xSql & "      , '' AS 休憩1開始時間, '' AS 休憩1終了時間 "
    xSql = xSql & "      , '' AS 休憩2開始時間, '' AS 休憩2終了時間 "
    xSql = xSql & "      , '' AS 休憩3開始時間, '' AS 休憩3終了時間 "
	xSql = xSql & "	     , E_応援F.実労働時間 AS ｼﾌﾄ時間 "
	xSql = xSql & "	     , 1 AS 応援ﾌﾗｸﾞ "
    If (apintSearch = "0") Then
    '日別のみ
        xSql = xSql & "	     , 0 AS 応援時間 "
    Else
    '従業員別のみ
        xSql = xSql & "	     , E_勤怠F.店舗CD AS 所属店舗CD "
    End If
	xSql = xSql & "	  FROM E_応援F WITH(NOLOCK) "
	xSql = xSql & "   LEFT JOIN M_社員 WITH(NOLOCK) "
    xSql = xSql & "     ON E_応援F.企業CD = M_社員.企業CD "
    xSql = xSql & "    AND E_応援F.社員CD = M_社員.社員CD "

	if (apintSearch = "1") then
	'従業員別のみ
		xSql = xSql & " INNER JOIN E_勤怠F WITH(NOLOCK) "
		xSql = xSql & "    ON E_応援F.企業CD = E_勤怠F.企業CD "
		xSql = xSql & "   AND E_応援F.年月日 = E_勤怠F.年月日 "
		xSql = xSql & "   AND E_応援F.社員CD = E_勤怠F.社員CD "
	end if
	xSql = xSql & "  WHERE E_応援F.企業CD = " & aglngKigyoCd
	if (apintSearch = "1") then
	'従業員別
		If aglngTenpoCd <> "" Then
            xSql = xSql & " AND E_応援F.店舗CD = CASE WHEN E_勤怠F.店舗CD = " & aglngTenpoCd & " THEN E_応援F.店舗CD ELSE " & aglngTenpoCd & " END "
		End If
		If aglngBusyoCd <> "0" Then
        	xSql = xSql & " AND ( RIGHT('00000000' + CAST(E_応援F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_応援F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	        if (apintSearch = "1") then
	        '従業員別のみ
    	        xSql = xSql & " OR ( E_勤怠F.店舗CD = " & aglngTenpoCd
        	    xSql = xSql & "     AND RIGHT('00000000' + CAST(E_勤怠F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_勤怠F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
        	    xSql = xSql & "    ) "
            End If
        	xSql = xSql & " ) "

		End If
	else
	'日別のみ（従業員別は応援データも表示する必要があるから）
		If aglngTenpoCd <> "" Then
			xSql = xSql & " AND E_応援F.店舗CD = " & aglngTenpoCd
		End If
		If aglngBusyoCd <> "0" Then
        	xSql = xSql & " AND RIGHT('00000000' + CAST(E_応援F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_応援F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
		End If
	end if
	If agstrSyainCd <> "" Then
		xSql = xSql & " AND M_社員.表示用社員CD = " & agstrSyainCd
	End If
	xSql = xSql & "    AND E_応援F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	xSql = xSql & " ) 人員配置F "

	'【E_人員配置F・店舗計】
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "	      SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日,COUNT(E_人員配置F.企業CD) AS 店舗ｼﾌﾄ人数 "
	xSql = xSql & "	        FROM ( "
	xSql = xSql & "	              SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日,E_人員配置F.社員CD,M_社員.表示用社員CD "
	xSql = xSql & "	                FROM E_人員配置F WITH(NOLOCK) "
	xSql = xSql & "                 LEFT JOIN M_社員 WITH(NOLOCK) "
	xSql = xSql & "                   ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "                  AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "	                LEFT JOIN VM_勤怠基本勤務区分設定 WITH(NOLOCK) "
	xSql = xSql & "	                  ON E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "	                 AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "	                 AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "                WHERE VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日,E_人員配置F.社員CD,表示用社員CD "
	xSql = xSql & "              ) E_人員配置F "
	xSql = xSql & "        WHERE E_人員配置F.企業CD = " & aglngKigyoCd
	If aglngTenpoCd <> "" Then
		xSql = xSql & "      AND E_人員配置F.店舗CD = " & aglngTenpoCd
	End If
	If agstrSyainCd <> "" Then
		xSql = xSql & "      AND E_人員配置F.表示用社員CD = " & agstrSyainCd
	End If
	xSql = xSql & "          AND E_人員配置F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	Select Case agstrJyugyoinKbn
	Case 0
		' 社員の場合
		xSql = xSql & "      AND M_社員.社員区分 = 0 "
	Case 1
		' PAの場合
		xSql = xSql & "      AND M_社員.社員区分 <> 0 "
	End Select
	xSql = xSql & "        GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日"
	xSql = xSql & "            ) W_店舗計 "  
	xSql = xSql & "    ON 人員配置F.企業CD = W_店舗計.企業CD "
	xSql = xSql & "   AND 人員配置F.店舗CD = W_店舗計.店舗CD "  
	xSql = xSql & "   AND 人員配置F.年月日 = W_店舗計.年月日 "
	
	'【E_人員配置F・部署計】
	xSql = xSql & "  LEFT JOIN ( "
	xSql = xSql & "       SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD,E_人員配置F.部署CD,E_人員配置F.年月日,COUNT(E_人員配置F.企業CD) AS 部署ｼﾌﾄ人数"
	xSql = xSql & "         FROM ( "
	xSql = xSql & "               SELECT E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日,E_人員配置F.部署CD,E_人員配置F.社員CD,M_社員.表示用社員CD "
	xSql = xSql & "                 FROM E_人員配置F WITH(NOLOCK) "
	xSql = xSql & "                 LEFT JOIN M_社員 WITH(NOLOCK) "
	xSql = xSql & "                   ON E_人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "                  AND E_人員配置F.社員CD = M_社員.社員CD "
	xSql = xSql & "                 LEFT JOIN VM_勤怠基本勤務区分設定 WITH(NOLOCK) "
	xSql = xSql & "                   ON E_人員配置F.企業CD = VM_勤怠基本勤務区分設定.企業CD "
	xSql = xSql & "                  AND CASE WHEN M_社員.新店舗開始日 <= E_人員配置F.年月日 THEN M_社員.新店舗CD ELSE M_社員.店舗CD END = VM_勤怠基本勤務区分設定.店舗CD "
	xSql = xSql & "                  AND E_人員配置F.勤務区分 = VM_勤怠基本勤務区分設定.区分 "
	xSql = xSql & "                WHERE VM_勤怠基本勤務区分設定.種別 = 0 "
	xSql = xSql & "                GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.年月日,E_人員配置F.部署CD,E_人員配置F.社員CD,M_社員.表示用社員CD "
	xSql = xSql & "              ) E_人員配置F "
	xSql = xSql & "        WHERE E_人員配置F.企業CD = " & aglngKigyoCd
	If aglngTenpoCd <> "" Then
		xSql = xSql & "      AND E_人員配置F.店舗CD = " & aglngTenpoCd
	End If
	If aglngBusyoCd <> "0" Then
        xSql = xSql & "     AND RIGHT('00000000' + CAST(E_人員配置F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(E_人員配置F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
	End If
	If agstrSyainCd <> "" Then
		xSql = xSql & "      AND E_人員配置F.表示用社員CD = " & agstrSyainCd
	End If
	xSql = xSql & "          AND E_人員配置F.年月日 between '" & agstrNengetuFrom & "' and '" & agstrNengetuTo & "' "
	Select Case agstrJyugyoinKbn
	Case 0
		' 社員の場合
		xSql = xSql & "      AND M_社員.社員区分 = 0 "
	Case 1
		' PAの場合
		xSql = xSql & "      AND M_社員.社員区分 <> 0 "
	End Select
	xSql = xSql & "        GROUP BY E_人員配置F.企業CD,E_人員配置F.店舗CD, E_人員配置F.部署CD,E_人員配置F.年月日 "  
	xSql = xSql & "            ) W_部署計 "  
	xSql = xSql & "    ON 人員配置F.企業CD = W_部署計.企業CD "
	xSql = xSql & "   AND 人員配置F.店舗CD = W_部署計.店舗CD "  
	xSql = xSql & "   AND 人員配置F.部署CD = W_部署計.部署CD "  
	xSql = xSql & "   AND 人員配置F.年月日 = W_部署計.年月日 "
	
	xSql = xSql & "  LEFT JOIN M_企業 WITH(NOLOCK) "
	xSql = xSql & "    ON 人員配置F.企業CD = M_企業.企業CD "
	
	xSql = xSql & "  LEFT JOIN M_店舗 WITH(NOLOCK) "
	xSql = xSql & "    ON 人員配置F.企業CD = M_店舗.企業CD "
	xSql = xSql & "   AND 人員配置F.店舗CD = M_店舗.店舗CD "
	
	xSql = xSql & "  LEFT JOIN M_部署 WITH(NOLOCK) "
	xSql = xSql & "    ON 人員配置F.企業CD = M_部署.企業CD "
	xSql = xSql & "   AND 人員配置F.部署CD = M_部署.部署CD "
	
	xSql = xSql & "  LEFT JOIN M_社員 WITH(NOLOCK) "
	xSql = xSql & "    ON 人員配置F.企業CD = M_社員.企業CD "
	xSql = xSql & "   AND 人員配置F.社員CD = M_社員.社員CD "

	xSql = xSql & " WHERE 人員配置F.企業CD = " & aglngKigyoCd
	if (apintSearch = "0") then
	'日別のみ（従業員別は応援データも表示する必要があるから）
		If aglngTenpoCd <> "" Then
			xSql = xSql & " AND 人員配置F.店舗CD = " & aglngTenpoCd
		End If
		If aglngBusyoCd <> "0" Then
            xSql = xSql & " AND RIGHT('00000000' + CAST(人員配置F.企業CD AS VARCHAR), 8) + RIGHT('0000' + CAST(人員配置F.部署CD AS VARCHAR), 4) = '" & aglngBusyoCd & "'"
		End If
	end if
	If agstrSyainCd <> "" Then
		xSql = xSql & " AND M_社員.表示用社員CD = " & agstrSyainCd
	End If
	xSql = xSql & "   AND 人員配置F.年月日 BETWEEN '" & agstrNengetuFrom & "' AND '" & agstrNengetuTo & "' "
	Select Case agstrJyugyoinKbn
	Case 0
		' 社員の場合
		xSql = xSql & " AND M_社員.社員区分 = 0 "
	Case 1
		' PAの場合
		xSql = xSql & " AND M_社員.社員区分 <> 0 "
	End Select

	objConn.Execute xSql
    
	If Err.Number <> 0 Then
		Call csOutputLogTxt(Err.Number, "afCreateWorkTable_S(crw.asp):" & Err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		Call asErrorHTML(SQL_NG)
		Exit Function
	End If


	afCreateWorkTable_S = True
	
End Function
%>
<%
Function afUpdateWkData()
'************************************************************************
'*  関数名　　: function afUpdateWkData() 
'*  版数　　　: 001
'*  機能概要　: WKデータ更新
'*  引数　　　: 無し
'*  戻り値　　: True:成功、False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
	Dim xSql
	Dim xIdx
	Dim xstrJoinSql
	Dim xstrItemKigyoCD_L
	Dim xstrItemKigyoNM_L
	Dim xstrItemKigyoDisp_R
	Dim xstrItemTenpoNM
	Dim xYMD
	
	
	
	afUpdateWkData = False

On Error Resume Next
	
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(apstrKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		apintError = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
		Exit Function
	End If


    xYMD = agstrNengetuFrom
	'----------------------------------------------
	'帳票表示名称を更新
	'----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVE_ｼﾌﾄ表15日" 
	xSql = xSql & "   SET 企業CDL  = WK_マスタ.企業CDL"
	xSql = xSql & "     , 企業名称L  = WK_マスタ.企業名称L"
	xSql = xSql & "     , 店舗名称  = WK_マスタ.店舗名称"
	xSql = xSql & "     , 企業名称R  = WK_マスタ.企業名称R"

    For xIdx = 1 To 14
	    xSql = xSql & " , 曜日区分" & xIdx & " = CASE WHEN EXISTS (SELECT * FROM [M_祝祭日] WITH(NOLOCK) WHERE [M_祝祭日].[年月日] = '" & xYMD & "')"
	    xSql = xSql & "                               THEN '2'"
	    xSql = xSql & "                               WHEN CAST(DATEPART(w, CAST('" & xYMD & "' AS DATETIME)) AS VARCHAR) = '1'"
	    xSql = xSql & "                               THEN '2'"
	    xSql = xSql & "                               WHEN CAST(DATEPART(w, CAST('" & xYMD & "' AS DATETIME)) AS VARCHAR) = '7'"
	    xSql = xSql & "                               THEN '1'"
	    xSql = xSql & "                               ELSE '0'"
	    xSql = xSql & "                          END"

        xYMD =  Format(DateAdd("d", 1, xYMD), "yyyy/mm/dd")
    Next

	xSql = xSql & "  FROM SVE_ｼﾌﾄ表15日" 
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "(SELECT WK_TBL.企業CD"
	xSql = xSql & "     , " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & "     , " & xstrItemKigyoNM_L   & " AS 企業名称L"
	xSql = xSql & "     , WK_TBL.店舗CD"
	xSql = xSql & "     , " & xstrItemTenpoNM     & " AS 店舗名称"
	xSql = xSql & "     , " & xstrItemKigyoDisp_R & " AS 企業名称R"
	xSql = xSql & "  FROM "
	xSql = xSql & " (select * "
	xSql = xSql & "  FROM SVE_ｼﾌﾄ表15日 " 
	xSql = xSql & " WHERE 作成日時 = '" & agstrSystemdate & "'"
	xSql = xSql & "   AND SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	xSql = xSql & "       ) WK_TBL"
	xSql = xSql & xstrJoinSql
	xSql = xSql & " )WK_マスタ "
	xSql = xSql & "    ON SVE_ｼﾌﾄ表15日" & ".企業CD = WK_マスタ.企業CD"
	xSql = xSql & "   AND SVE_ｼﾌﾄ表15日" & ".店舗CD = WK_マスタ.店舗CD"
	xSql = xSql & " WHERE 作成日時 = '" & agstrSystemdate & "'"
	xSql = xSql & "   AND SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & "   AND サーバー名 = '" & apstrServerName & "'"
	

	'SQL実行
	objConn.EXECUTE xSql
	
	If err <> 0 Then
		'エラー
	    apintError = SQL_NG
		Call csOutputLogTxt(err.number, "afUpdateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	End If	
	
	afUpdateWkData = True
	
end function
%>		

<%
Function afReportHTML()
'************************************************************************
'*  関数名　　: Function afReportHTML() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示HTMLの作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
	Dim xSql
	Dim xobjSvf		'帳票エンジン
	
On Error Resume Next
	
	afReportHTML = False
	
	
	'帳票データ抽出用SQL
	xSql = ""
	xSql = "SELECT SVE_ｼﾌﾄ表15日.* "
	xSql = xSql & ",RIGHT('00000000' + CONVERT(Varchar,SVE_ｼﾌﾄ表15日.企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,SVE_ｼﾌﾄ表15日.店舗CD), 4) AS 改ページキー "
	xSql = xSql & ",VM_店舗別勤怠設定.時間表示方法 "
    xSql = xSql & "," & cfConvertDecimalToSexagesimalSql("SVE_ｼﾌﾄ表15日.ｼﾌﾄ時間","ｼﾌﾄ時間60")
	
    xSql = xSql & " FROM SVE_ｼﾌﾄ表15日 WITH(NOLOCK) "

	xSql = xSql & " LEFT JOIN VM_店舗別勤怠設定 WITH(NOLOCK) "
	xSql = xSql & " ON [SVE_ｼﾌﾄ表15日].[企業CD] = [VM_店舗別勤怠設定].[企業CD]"
	xSql = xSql & " AND [SVE_ｼﾌﾄ表15日].[店舗CD] = [VM_店舗別勤怠設定].[店舗CD]"


	xSql = xSql & " LEFT JOIN M_店舗部署設定 WITH(NOLOCK) "
	xSql = xSql & " ON [SVE_ｼﾌﾄ表15日].[企業CD] = [M_店舗部署設定].[企業CD]"
	xSql = xSql & " AND [SVE_ｼﾌﾄ表15日].[店舗CD] = [M_店舗部署設定].[店舗CD]"
	xSql = xSql & " AND [SVE_ｼﾌﾄ表15日].[部署CD] = [M_店舗部署設定].[部署CD]"

	xSql = xSql & " WHERE SVE_ｼﾌﾄ表15日.作成日時 = '" & agstrSystemdate & "'"
	xSql = xSql & " AND SVE_ｼﾌﾄ表15日.SESSIONID = '" & agstrSessionID & "'"
	xSql = xSql & " AND SVE_ｼﾌﾄ表15日.サーバー名 = '" & apstrServerName & "'"

    xSql = xSql & " ORDER BY SVE_ｼﾌﾄ表15日.企業CD,SVE_ｼﾌﾄ表15日.店舗CD,"
	xSql = xSql & "       CASE WHEN VM_店舗別勤怠設定.部署管理単位 = 0 THEN 0"   
	xSql = xSql & "       ELSE ISNULL(M_店舗部署設定.部署表示順,9999)"
	xSql = xSql & "       END,"
    xSql = xSql & " SVE_ｼﾌﾄ表15日.部署CD, SVE_ｼﾌﾄ表15日.表示用社員CD "

	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, false)
	Case SQL_NG
		'SQLエラー
		apintError = SQL_NG        
		Call csOutputLogTxt(err.number, "afReportHTML(crw.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		Exit Function
	Case SQL_DATA_NONE
		'データ無し
		apintError = SQL_DATA_NONE
		Exit Function
	End Select
	
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "ter160.xml"
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CLng(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(false, apstrSysDate)
	End If
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		'ﾎﾟｯﾌﾟｱｯﾌﾟでPDF表示%>
		<script language="javascript">
		<!--
    var jOption
    jOption = ''
    jOption = jOption + 'width = 900'
    jOption = jOption + ',height = 600'
    jOption = jOption + ',left = 50'
    jOption = jOption + ',top = 50'
    jOption = jOption + ',menubar = no'
    jOption = jOption + ',toolbar = no'
    jOption = jOption + ',location = no'
    jOption = jOption + ',status = no'
    jOption = jOption + ',resizable = yes'
    jOption = jOption + ',scrollbars = no'
    SubPdfWin = window.open('../ter160/pop_pdf.asp?hidPdfName=<%=fName%>', '', jOption)

    //-->
		</script>

<%		
	Else
		'出力ｴﾗｰ
		Call SendRunReportError()
	End If	
	
	afReportHTML = True
	
End Function
%>
<%
Function afCreateSQL()
'************************************************************************
'*  関数名　　: Sub afCreateSQL() 
'*  機能概要　: 明細取得SQLの作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'*            : Rev 21.8.16  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 倉元
'************************************************************************
Dim xCnt
Dim xField
Dim xMeisaiData()

    '----------------------------------------------
    '　結果表示処理(1:明細表示 2:PDFﾎﾟｯﾌﾟｱｯﾌﾟ)分岐
    '----------------------------------------------
    apstrSQL = ""
    apstrSQL = apstrSQL & "SELECT "
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.企業名称,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.店舗名称,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.部署CD,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.部署名称,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.年月日,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.表示用社員CD,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.氏名,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.時間帯,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.ｼﾌﾄ時間,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.店舗ｼﾌﾄ人数計,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.部署ｼﾌﾄ人数計,"
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.応援ﾌﾗｸﾞ, "
    apstrSQL = apstrSQL & "VM_店舗別勤怠設定.時間表示方法,"
	apstrSQL = apstrSQL & "CASE WHEN M_祝祭日.年月日 IS NOT NULL "
	apstrSQL = apstrSQL & "     THEN 'colorHoliday' "
	apstrSQL = apstrSQL & "     ELSE 'colorWeekDay' + CONVERT(varchar, DATEPART(weekday, SVE_ｼﾌﾄ表.年月日)) "
	apstrSQL = apstrSQL & "END AS 曜日文字色スタイル, "
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.休憩時間帯1, "
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.休憩時間帯2, "
    apstrSQL = apstrSQL & "SVE_ｼﾌﾄ表.休憩時間帯3 "


    apstrSQL = apstrSQL & " FROM SVE_ｼﾌﾄ表 WITH(NOLOCK) "

	'JOIN(VM_店舗別勤怠設定)
	apstrSQL = apstrSQL & "   LEFT JOIN VM_店舗別勤怠設定 WITH(NOLOCK) "
	apstrSQL = apstrSQL & "     ON SVE_ｼﾌﾄ表.企業CD = VM_店舗別勤怠設定.企業CD "
	apstrSQL = apstrSQL & "    AND SVE_ｼﾌﾄ表.店舗CD = VM_店舗別勤怠設定.店舗CD "

	'M_祝祭日マスタ
	apstrSQL = apstrSQL & "  LEFT JOIN M_祝祭日 WITH(NOLOCK) "
	apstrSQL = apstrSQL & "    ON SVE_ｼﾌﾄ表.年月日 = M_祝祭日.年月日 "


    If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_TENPO) Then
    '店舗単位
	    apstrSQL = apstrSQL & " LEFT JOIN M_店舗部署設定 WITH(NOLOCK) "
		apstrSQL = apstrSQL & " ON [SVE_ｼﾌﾄ表].[企業CD] = [M_店舗部署設定].[企業CD]"
		apstrSQL = apstrSQL & " AND [SVE_ｼﾌﾄ表].[店舗CD] = [M_店舗部署設定].[店舗CD]"
		apstrSQL = apstrSQL & " AND [SVE_ｼﾌﾄ表].[部署CD] = [M_店舗部署設定].[部署CD]"

    End If

    apstrSQL = apstrSQL & "WHERE SVE_ｼﾌﾄ表.作成日時 = '" & agstrSystemDate & "' "
    apstrSQL = apstrSQL & "AND SVE_ｼﾌﾄ表.SESSIONID = '" & agstrSessionID & "' " 
    apstrSQL = apstrSQL & "AND SVE_ｼﾌﾄ表.サーバー名 = '" & apstrServerName & "' "

 	apstrSQL = apstrSQL & " ORDER BY "
 	
 	if (apintSearch = "0") then
 	'日別
        '部署管理単位    
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_KIGYO) Then
        '企業単位
		    apstrSQL = apstrSQL & "       CASE WHEN SVE_ｼﾌﾄ表.企業CD = " & aglngKigyoCd & " THEN 0 ELSE SVE_ｼﾌﾄ表.企業CD END"
		    apstrSQL = apstrSQL & "     , SVE_ｼﾌﾄ表.店舗CD,SVE_ｼﾌﾄ表.部署CD,SVE_ｼﾌﾄ表.応援ﾌﾗｸﾞ,SVE_ｼﾌﾄ表.表示用社員CD "
        Else
        '店舗単位
		    apstrSQL = apstrSQL & "       CASE WHEN SVE_ｼﾌﾄ表.企業CD = " & aglngKigyoCd & " THEN 0 ELSE SVE_ｼﾌﾄ表.企業CD END"
		    apstrSQL = apstrSQL & "     , SVE_ｼﾌﾄ表.店舗CD,ISNULL(M_店舗部署設定.部署表示順,9999),SVE_ｼﾌﾄ表.部署CD,SVE_ｼﾌﾄ表.応援ﾌﾗｸﾞ,SVE_ｼﾌﾄ表.表示用社員CD "
        End If        
 	
 	else
 	'従業員別
        '部署管理単位    
        If (Clng(apintFlagManageBusho) = P_CON_BUSHO_MANAGE_FLAG_KIGYO) Then
 		    apstrSQL = apstrSQL & "       CASE WHEN SVE_ｼﾌﾄ表.企業CD = " & aglngKigyoCd & " THEN 0 ELSE SVE_ｼﾌﾄ表.企業CD END"
		    apstrSQL = apstrSQL & "     , SVE_ｼﾌﾄ表.年月日,SVE_ｼﾌﾄ表.応援ﾌﾗｸﾞ,SVE_ｼﾌﾄ表.店舗CD,SVE_ｼﾌﾄ表.部署CD "
        Else
        '店舗単位
 		    apstrSQL = apstrSQL & "       CASE WHEN SVE_ｼﾌﾄ表.企業CD = " & aglngKigyoCd & " THEN 0 ELSE SVE_ｼﾌﾄ表.企業CD END"
		    apstrSQL = apstrSQL & "     , SVE_ｼﾌﾄ表.年月日,SVE_ｼﾌﾄ表.応援ﾌﾗｸﾞ,SVE_ｼﾌﾄ表.店舗CD,ISNULL(M_店舗部署設定.部署表示順,9999),SVE_ｼﾌﾄ表.部署CD "
        End If  
 	end if
 	
    'ﾃﾞｰﾀを取得
    Select Case cfMkArraySearchData(apstrSQL, xCnt, xMeisaiData, False)
    Case SQL_DATA_NONE
    'データ無し処理
        Call asErrorHTML(SQL_DATA_NONE)
        Exit Function
    Case SQL_NG
    'Dbエラー時処理
        Call asErrorHTML(SQL_NG)
        Call csOutputLogTxt(Err.Number, "afCreateSQL(crw.asp):" & Err.Description & "【SQL】" & apstrSQL, "Error", apstrPgID)
        Exit Function
    End Select

    asMakeMeisaiData(xMeisaiData)

    afCreateSQL = True


End function
%>
<%
Sub asMakeMeisaiHTML_H()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML_H() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'************************************************************************

Dim xIdx
Dim xBushoCd	
Dim xBGColor
			
	xBushoCd = 0
		
%>
	<form name="frmMeisai">
	
<!-- 明細部 -->
	<br>

	<div id="divMeisaiTable">
	
		<table style="width:100%; padding-left:5px; padding-right:5px;" class="tbl_radius tbl_shadow tbl_center">

		<!-- タイトル部 -->
		<tr>
			<td class="cell_header cell_center" width="50%" nowrap>氏名</td>
			<td class="cell_header cell_center" width="35%" nowrap>時間帯</td>
			<td class="cell_header cell_center" width="15%" nowrap>時間</td>
		</tr>
		 
	<%	for xIdx = 0 to UBound(apstrMeisaiData, 2)%>
	
			<%if (xIdx = 0) then%>
				<%if (apintFcKbn = 1) or (apintFcKbn = 2) then
				'ｼﾞｰ・ｻﾞｰのときのみ企業名を表示
				%>
				<tr>
					<td class="cell_header2 cell_left" colspan="3" nowrap>企業名：<%=apstrMeisaiData(P_CON_COL_KIGYONM, xIdx)%></td>
				</tr>
				<%end if%>
				<tr>
					<td class="cell_header3 cell_left" colspan="3" nowrap>店舗名：<%=apstrMeisaiData(P_CON_COL_TENPONM, xIdx)%>
						【シフト人数 <%=apstrMeisaiData(P_CON_COL_SHIFUTO_TENPONINZU, xIdx)%>人】</td>
				</tr>			
			
			<%end if%>
			
			<%if (Clng(xBushoCd) <> Clng(apstrMeisaiData(P_CON_COL_BUSHOCD, xIdx))) then%>
				<tr>
					<td class="cell_header4 cell_left" colspan="3" nowrap>部署名：<%=apstrMeisaiData(P_CON_COL_BUSHONM, xIdx)%>
						【シフト人数 <%=apstrMeisaiData(P_CON_COL_SHIFUTO_BUSHONINZU, xIdx)%>人】</td>
				</tr>			
			
			<%	xBushoCd = apstrMeisaiData(P_CON_COL_BUSHOCD, xIdx)
			end if%>	
 	
			<tr>
			
				<%if (apstrMeisaiData(P_CON_COL_OUENFLG, xIdx) = "0") then
				'通常データ
					xBGColor = "cell_field"			'緑色
				else
				'応援データ
					xBGColor = "cell_field_even"	'黄色
				end if%>
			    
                <%select case Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx))%>
                    <%case P_CON_KYUKEI_KUBUN_JIKANTAI%>
				    <!-- 氏名 -->
				    <td class="<%=xBGColor%> cell_left" style="height:10%"><%=apstrMeisaiData(P_CON_COL_SHIMEI, xIdx)%></td>
                    <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_1%>
				    <!-- 休憩１ -->
				    <td class="<%=xBGColor%> cell_right" style="height:10%">休憩１</td>
                    <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_2%>
				    <!-- 休憩２ -->
				    <td class="<%=xBGColor%> cell_right" style="height:10%">休憩２</td>
                    <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_3%>
				    <!-- 休憩３ -->
				    <td class="<%=xBGColor%> cell_right" style="height:10%">休憩３</td>
                <%end select%>

                <%if (Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx)) = P_CON_KYUKEI_KUBUN_JIKANTAI) Then%>
				    <!-- 時間帯 -->
				    <td class="<%=xBGColor%> cell_center" style="height:10%"><b><%=apstrMeisaiData(P_CON_COL_JIKANTAI, xIdx)%></b></td>
                <%else%>
                    <!-- 休憩時間帯 -->
                    <td class="<%=xBGColor%> cell_center" style="height:10%"><%=apstrMeisaiData(P_CON_COL_JIKANTAI, xIdx)%></td>
                <%end if%>

				<!-- 時間 -->
				<td class="<%=xBGColor%> cell_right" style="height:10%">
                <%
                If (Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx)) = P_CON_KYUKEI_KUBUN_JIKANTAI) Then
                    If (Clng(apstrMeisaiData(P_CON_COL_TIMEDISP, xIdx)) = P_CON_TIMEDISP_10) Then
                    '10進表示%> 
                       <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx),2)%>
                    <%
                    Else
                    '60進表示%>
                        <%=cfConvertDecimalToSexagesimal(CDbl(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx)))%>
                    <%
                    End If
                End If
                %>
				    </td>

			</tr>
			
	<%  next %> 
			<tr>
				<td colspan="3"><span style="font-size: 8pt;">※時間帯は出勤時間、退勤時間を表示しています。</span></td>
			</tr>
		</table>

	</div>
</form>

<%
end sub
%>
<%
Sub asMakeMeisaiHTML_J()
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiHTML_J() 
'*  機能概要　: 明細HTML作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 12.4.10 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'*            : Rev 17.9.29  No.17_055 シフト休憩対応 by 松尾
'************************************************************************
Dim xIdx
Dim xShainCd	
Dim xBGColor
			
	xShainCd = 0
		
%>
	<form name="frmMeisai">
	
<!-- 明細部 -->
	<br>

	<div id="divMeisaiTable">
						
		<!-- タイトル部 -->
		<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'ｽﾏｰﾄﾌｫﾝ端末の場合
		%>
            <table style="width:94%; margin-left:3%; margin-right:3%;" class="tbl_radius tbl_shadow tbl_center">
		    <tr>
			    <td class="cell_header cell_center" width="50%" nowrap>日付</td>
			    <td class="cell_header cell_center" width="35%" nowrap>時間帯</td>
			    <td class="cell_header cell_center" width="15%" nowrap>時間</td>
		    </tr>

		<%else
		'PC
		%>
            <table width="530px" class="tbl_radius tbl_shadow tbl_center">
		    <tr>
			    <td class="cell_header cell_center" width="250px" nowrap>日付</td>
			    <td class="cell_header cell_center" width="150px" nowrap>時間帯</td>
			    <td class="cell_header cell_center" width="100px" nowrap>時間</td>
		    </tr>

        <%end if%>

		 
	<%	for xIdx = 0 to UBound(apstrMeisaiData, 2)%>
			
			<%if (Clng(xShainCd) <> Clng(apstrMeisaiData(P_CON_COL_SHAINCD, xIdx))) then%>
				<tr>
					<td class="cell_header3 cell_left" nowrap colspan="3">氏名：<%=apstrMeisaiData(P_CON_COL_SHIMEI, xIdx)%></td>
				</tr>			
			
			<%	xShainCd = apstrMeisaiData(P_CON_COL_SHAINCD, xIdx)
			end if%>	
 	
				<tr>
			
				<%if (apstrMeisaiData(P_CON_COL_OUENFLG, xIdx) = "0") then
				'通常データ
					xBGColor = "cell_field"			'緑色
				%>
				
                    <%select case Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx))%>
                        <%case P_CON_KYUKEI_KUBUN_JIKANTAI%>
					    <!-- 年月日 -->
					    <td class="<%=xBGColor%> cell_left " style="height:30px"><%=apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)%>
                            (<span class="<%= apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xIdx)%>"><%= WeekDayName(Weekday(apstrMeisaiData(P_CON_COL_NENGAPPI, xIdx)), True) %></span>)</td>
                        <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_1%>
                        <!-- 休憩１ -->
					    <td class="<%=xBGColor%> cell_right " style="height:30px">休憩１</td>
                        <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_2%>
                        <!-- 休憩２ -->
					    <td class="<%=xBGColor%> cell_right " style="height:30px">休憩２</td>
                        <%case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_3%>
                        <!-- 休憩３ -->
					    <td class="<%=xBGColor%> cell_right " style="height:30px">休憩３</td>
                    <%end select%>
					
				<%else
				'応援データ
					xBGColor = "cell_field_even"	'黄色
				%>
					<!-- 応援データ -->
					<td class="<%=xBGColor%> cell_left">
					
					<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
					'ｽﾏｰﾄﾌｫﾝ端末の場合
					%>
						<button class="disabledSwitchBtn" onclick="asDisabledSwitch(<%=xIdx%>);return false;" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
							<span id="fontYajirushi_<%=xIdx%>" class="disabledSwitchFont">▼★</span>
						</button>				
					<%else
					'PC
					%>

						<button class="disabledSwitchBtn_pc" onclick="asDisabledSwitch_pc(<%=xIdx%>);return false;" id="btnYajirushi_<%=xIdx%>" name="btnYajirushi_<%=xIdx%>">
							<span id="fontYajirushi_<%=xIdx%>" class="rotation90">▼</span>
						</button>
						
					<%end if%>
					&nbsp;&nbsp;&nbsp;&nbsp;応&nbsp;&nbsp;援
					</td>
				<%end if%>

                <%if (Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx)) = P_CON_KYUKEI_KUBUN_JIKANTAI) Then%>
				    <!-- 時間帯 -->
				    <td class="<%=xBGColor%> cell_center" style="height:30px"><b><%=apstrMeisaiData(P_CON_COL_JIKANTAI, xIdx)%></b></td>
                <%else%>
                    <!-- 休憩時間帯 -->
				    <td class="<%=xBGColor%> cell_center" style="height:30px"><%=apstrMeisaiData(P_CON_COL_JIKANTAI, xIdx)%></td>
                <%end if%>
				<!-- 時間 -->
				<td class="<%=xBGColor%> cell_right" style="height:30px">
                    
                <%
                If (Clng(apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xIdx)) = P_CON_KYUKEI_KUBUN_JIKANTAI) Then
                    If (Clng(apstrMeisaiData(P_CON_COL_TIMEDISP, xIdx)) = P_CON_TIMEDISP_10) Then
                    '10進表示%> 
                       <%=cfRoundFormatNumber(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx),2)%>
                    <%
                    Else
                    '60進表示%>
                        <%=cfConvertDecimalToSexagesimal(CDbl(apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xIdx)))%>
                    <%
                    End If
                End If
                %>
				</td>

			</tr>
			
			<%if (apstrMeisaiData(P_CON_COL_OUENFLG, xIdx) = "1") then %>
					<tr>
						<td id="divFoodMeisaiT_<%=xIdx%>" style="display:none;height:30px" class="cell_field_even cell_left" nowrap colspan="3">
							店舗名：<%=apstrMeisaiData(P_CON_COL_TENPONM, xIdx)%>
						</td>
					</tr>
							
					<tr>
						<td id="divFoodMeisaiB_<%=xIdx%>" style="display:none;height:30px" class="cell_field_even cell_left" nowrap colspan="3">
							部署名：<%=apstrMeisaiData(P_CON_COL_BUSHONM, xIdx)%>
						</td>
					</tr>
					
			
															
			<%end if%>
			
	<%  next %> 
		</table>
		

	</div>
</form>


<%
end sub
%>
<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev12.7.9 新規作成 by 佐藤
'*            : Rev 15.9.14  №15_035 店舗ごとに部署作成・時間表記対応 by 佐藤
'************************************************************************
	Dim apstrMsg  'エラーメッセージ
	
	select case apintError
	case SQL_DATA_NONE
		'"検索データはありませんでした。"
		apstrMsg = MSG_INF007
	case SQL_NG
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		apstrMsg = MSG_ERR001
	case SQL_DATA_DEL
		'"ユーザによりデータが削除されています。<br>検索をやり直してください。"
		apstrMsg = MSG_ERR002
	case else
		'"処理がタイムアウトになりました。<br>時間をおいて再度実行してください。"
		apstrMsg = MSG_ERR001
	end select


	' 操作監視履歴に処理終了を記録
	if CLng(apintError) <> SQL_NG then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if
	
	'HTML作成
%>
<html>

<body>
  <form name="frmMeisai">
	<br>
	<table align="center" height="50px" width="100%">
	<tr align="center">
		<td nowrap align="center"><span style="color: red; font-weight: bold;"><%=apstrMsg%></span></td></tr>
	</table>
  </form>

<script Language="JavaScript">
<!--
    $("#idJyugyoinName").text('<%= apstrSyainNm %>');
    //-->
</script>
</body>

</html>
	
<%

end sub
%>

<%
Sub asMakeMeisaiData(ByRef xMeisaiData())
'************************************************************************
'*  関数名　　: Sub asMakeMeisaiData() 
'*  機能概要　: 明細表示用データを apstrMeisaiData にセットする
'*  引数　　　: xMeisaiData：休憩時間帯1,2,3 を 1 レコードに持つ明細データ
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 17.9.29 新規作成 by 松尾
'************************************************************************

    Dim i
    Dim xJikantai       ' 表示時間帯
    Dim xKyukeiKbn      ' 休憩時間区分
    Dim xJikantaiKbnArr ' ループ用の配列
    Dim xlngIndex       ' apstrMeisaiDataの参照用Index

    xKyukeiKbnArr = Array(P_CON_KYUKEI_KUBUN_JIKANTAI, P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_1, P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_2, P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_3)
    xlngIndex = 0

    ' 休憩時間帯 1～3 が全て入力されている前提で配列の領域を確保（項目数は休憩区分まで）
    Redim apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, (UBound(xMeisaiData, 2) + 1) * 4 - 1)

    '▼引数として入力された明細データのレコード数分ループ
    For i = 0 To UBound(xMeisaiData, 2)
        '▼時間帯と休憩時間帯 1～3 を参照し、時間帯データが存在するとき apstrMeisaiData にレコードを追加する
        For Each xKyukeiKbn In xKyukeiKbnArr

            Select Case xKyukeiKbn
                Case P_CON_KYUKEI_KUBUN_JIKANTAI
                    xJikantai = xMeisaiData(P_CON_COL_JIKANTAI, i)
                Case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_1
                    xJikantai = xMeisaiData(P_CON_COL_KYUKEI_JIKANTAI_1, i)
                Case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_2
                    xJikantai = xMeisaiData(P_CON_COL_KYUKEI_JIKANTAI_2, i)
                Case P_CON_KYUKEI_KUBUN_KYUKEI_JIKANTAI_3
                    xJikantai = xMeisaiData(P_CON_COL_KYUKEI_JIKANTAI_3, i)
            End Select

            If xJikantai <> "" Then
                apstrMeisaiData(P_CON_COL_KIGYONM, xlngIndex)            = xMeisaiData(P_CON_COL_KIGYONM, i)
                apstrMeisaiData(P_CON_COL_TENPONM, xlngIndex)            = xMeisaiData(P_CON_COL_TENPONM, i)
                apstrMeisaiData(P_CON_COL_BUSHOCD, xlngIndex)            = xMeisaiData(P_CON_COL_BUSHOCD, i)
                apstrMeisaiData(P_CON_COL_BUSHONM, xlngIndex)            = xMeisaiData(P_CON_COL_BUSHONM, i)
                apstrMeisaiData(P_CON_COL_NENGAPPI, xlngIndex)           = xMeisaiData(P_CON_COL_NENGAPPI, i)
                apstrMeisaiData(P_CON_COL_SHAINCD, xlngIndex)            = xMeisaiData(P_CON_COL_SHAINCD, i)
                apstrMeisaiData(P_CON_COL_SHIMEI, xlngIndex)             = xMeisaiData(P_CON_COL_SHIMEI, i)
                apstrMeisaiData(P_CON_COL_JIKANTAI, xlngIndex)           = xJikantai
                apstrMeisaiData(P_CON_COL_SHIFUTO_JIKAN, xlngIndex)      = xMeisaiData(P_CON_COL_SHIFUTO_JIKAN, i)
                apstrMeisaiData(P_CON_COL_SHIFUTO_TENPONINZU, xlngIndex) = xMeisaiData(P_CON_COL_SHIFUTO_TENPONINZU, i)
                apstrMeisaiData(P_CON_COL_SHIFUTO_BUSHONINZU, xlngIndex) = xMeisaiData(P_CON_COL_SHIFUTO_BUSHONINZU, i)
                apstrMeisaiData(P_CON_COL_OUENFLG, xlngIndex)            = xMeisaiData(P_CON_COL_OUENFLG, i)
                apstrMeisaiData(P_CON_COL_TIMEDISP, xlngIndex)           = xMeisaiData(P_CON_COL_TIMEDISP, i)
                apstrMeisaiData(P_CON_COL_YOUBI_COLOR, xlngIndex)        = xMeisaiData(P_CON_COL_YOUBI_COLOR, i)
                apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xlngIndex)       = xKyukeiKbn
                xlngIndex = xlngIndex + 1
            End If

        Next
    Next

    ' 余分な領域を解放
    Redim Preserve apstrMeisaiData(P_CON_COL_KYUKEI_KUBUN, xlngIndex - 1)

End Sub
%>
