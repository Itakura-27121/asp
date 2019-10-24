<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<% 
'************************************************************************
'*  ファイル名		: meisai.asp
'*  版数			: 010
'*  機能概要		: 明細画面を表示
'*  備考			:
'*  更新履歴		: 2002/10/02 Ver 001 新規作成 by 宮城
'*					: 2003/06/19 Ver 002 分類CD別帳票作成 by toho大森
'*					: 2004/09/24 Ver 003 2重クリック防止追加、ステータス表示 by 山村
'*					: 2005/01/25 Ver 004 AR2対応  by toho大森
'*					: 2005/06/20 Ver 005 発注単位→単価単位に修正  by 山村
'*					: 2005/06/24 Ver 006 レスポンス改善対応  by toho大森
'*					: 2005/07/07 Ver 007 返品伝票時の数量マイナス計上不具合対応  by toho大森
'*					: 2010/04/02 Ver 008 SVF化、ログ出力処理追加 by 鈴木
'*					: 2010/06/02 Ver 009 画面選択項目「出力区分」追加 by 樋野
'*					: 2010/11/22 Ver 010 ロケーション対応 by 鈴木
'*					: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'*					: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	
	'■ 変数宣言
	Dim apintErrCd			'エラーコード
	Dim aplngShiireCd		'ﾛｸﾞｵﾝ仕入先CD
	Dim aplngEigyoCD		'ﾛｸﾞｵﾝ営業所CD
	Dim apstrSysDate		'ｼｽﾃﾑ日付
	'前画面入力値
	Dim apintReqDisp		'表示条件(0:店舗別 1:食材別 2:分類別)
	Dim apintReqOutput		'出力区分(0:企業単位 1:店舗単位 2:全企業)
	Dim apintReqShitei		'日付指定(1:納品日 0:発注日)
	Dim apstrReqDate		'納品/発注日 FROM
	Dim apstrReqDateTo  	'納品/発注日 TO
	Dim apstrReqSelKigyo	'企業選択(NOSELECT:選択なし, その他:選択企業CD)
	Dim apstrReqSelLocation	'ﾛｹｰｼｮﾝ選択(NOSELECT:選択なし, その他:選択棚番)
	Dim apintReqRdoLocation	'ﾛｹｰｼｮﾝ区分(0:非表示 1:ﾍｯﾀﾞ表示 2:明細表示)
	Dim apintReqRdoTani 	'表示単位(0:単価単位 1:発注単位)
	
	Dim apstrLblNouhinbiDate	'納品日ラベル
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">
<script Language="JavaScript">
<!--

history.forward(); 
	
function ajPrevOn()
{
	parent.fraCommand.preview.disabled=false;
	parent.fraCommand.preview.src="../images/preview.gif";
}

//-->
</script>
</head>
<%
	'主処理
	Call asMain
%>


<%
Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 008
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/10/02 Ver 001 新規作成 by 宮城
'*  　　　　　: 2003/06/19 Ver 002 分類CD別帳票作成 by toho大森
'*  　　　　　: 2005/01/25 Ver 003 AR2対応  by toho大森
'*  　　　　　: 2005/06/20 Ver 004 発注単位→単価単位に修正  by 山村
'*  　　　　　: 2005/06/24 Ver 005 レスポンス改善対応  by toho大森
'*  　　　　　: 2005/07/07 Ver 007 返品伝票時の数量マイナス計上不具合対応  by toho大森
'*			　: 2010/06/02 Ver 008 画面選択項目「出力区分」追加 by 樋野
'*			　: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'************************************************************************
	
	'セッションチェック
	If Not cfSessionChk Then Exit Sub
	
	'ｾｯｼｮﾝ、ｼｽﾃﾑ値取得
	aplngShiireCd = CLng(Trim(CStr(Session("wk_ComCD"))))
	aplngEigyoCD  = CLng(Trim(CStr(Session("wk_BrcCD"))))
	apstrSysDate  = cfSetDatetime()
	
	'******* 進捗バー初期化 *******
	apcntStatus=20
	Call csSetPGSTATUS_H()
	
	
	'DB接続
	Call cfConnectDatabase
	
	'操作監視履歴作成処理
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)

	
	'前画面引継値の取得
	apintReqDisp        = CInt(Trim(CStr(Request("rdoDisp"))))		'表示条件
	apintReqOutput      = CInt(Trim(CStr(Request("rdoOutput"))))	'出力区分
	apintReqShitei      = CInt(Trim(CStr(Request("rdoHizuke"))))	'日付指定
	apstrReqDate        = Trim(CStr(Request("selYear"))) & "/" &  Trim(CStr(Request("selMonth"))) & "/" & Trim(CStr(Request("selDay")))
	apstrReqDateTo      = Trim(CStr(Request("selYearTo"))) & "/" &  Trim(CStr(Request("selMonthTo"))) & "/" & Trim(CStr(Request("selDayTo")))
	apstrReqSelKigyo    = Trim(CStr(Request("selKigyo")))			'選択企業CD
	apstrReqSelLocation = Trim(CStr(Request("selLocation")))		'選択棚番
	apintReqRdoLocation = CInt(Trim(CStr(Request("rdoLocation"))))	'ﾛｹｰｼｮﾝ区分
	apintReqRdoTani = CInt(Trim(CStr(Request("rdoTani"))))	        '表示単位
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'表示データ存在チェック
	If Not afIsExistsWorkData() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'ワークデータ登録
	If Not afInsertWorkData() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	'納品日ラベル取得
	If Not afGetLblNouhinbiDate() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
	'帳票出力処理実行
	If Not afOpenRpt() Then
		Call asErrorHTML
		Call CloseAndCleanup()
		Exit Sub
	End If
	
End Sub

Function afIsExistsWorkData()
'************************************************************************
'*  関数名		: Function afIsExistsWorkData() 
'*  版数		: 001
'*  機能概要	: ワークデータ存在チェック
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/04/02 Ver 001 asMainから関数化 by 鈴木
'*				: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'************************************************************************
	Dim xSql
	Dim xarrTempDataTbl()
	Dim xintTempDataCnt
	
	afIsExistsWorkData = False
	
    'S_入出荷予定伝票HFのデータ存在チェック
    xSql = ""
    xSql = xSql & "SELECT DISTINCT S_入出荷予定伝票HF.企業CD"
	xSql = xSql & "  FROM S_入出荷予定伝票HF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       S_入出荷予定伝票MF"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = S_入出荷予定伝票MF.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_企業店舗食材"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = VM_企業店舗食材.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = VM_企業店舗食材.店舗CD"
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & "    ON S_入出荷予定伝票HF.仕入先CD = M_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD = M_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 >= S_入出荷予定伝票HF.発注日"
	xSql = xSql & "            THEN VM_企業店舗食材.業者食材CD"
	xSql = xSql & "            ELSE VM_企業店舗食材.新業者食材CD"
	xSql = xSql & "        END = M_ﾛｹｰｼｮﾝ設定.業者食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾛｹｰｼｮﾝ"
	xSql = xSql & "    ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 = M_ﾛｹｰｼｮﾝ.棚番"
	xSql = xSql & " WHERE S_入出荷予定伝票HF.仕入先CD = " & aplngShiireCd
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD = " & aplngEigyoCD
	If apintReqShitei = 0 Then
		xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 >= '" & apstrReqDate & "'"
		xSql = xSql & "   AND S_入出荷予定伝票HF.発注日 <= '" & apstrReqDateTo & "'"
	Else
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 >= '" & apstrReqDate & "'"
		xSql = xSql & "   AND S_入出荷予定伝票HF.仕入日 <= '" & apstrReqDateTo & "'"
	End If
	If apstrReqSelKigyo <> "NOSELECT" Then
		xSql = xSql & "   AND S_入出荷予定伝票HF.企業CD = " & apstrReqSelKigyo
	End If
	Select Case apstrReqSelLocation
		Case "NOSELECT"
		Case "99999"
			xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 Is Null"
		Case Else
			xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 = " & apstrReqSelLocation
	End Select
	'SQL実行
	Select Case cfMkArraySearchData(xSql, xintTempDataCnt, xarrTempDataTbl, False)
		Case SQL_NG
			apintErrCd = 99
			Call csOutputLogTxt(err.number, "afIsExistsWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			apintErrCd = 1		
			Exit Function
	End Select
	
	'正常終了
	afIsExistsWorkData = True
End Function

Function afInsertWorkData()
'************************************************************************
'*  関数名		: Function afInsertWorkData() 
'*  版数		: 002
'*  機能概要	: ワークデータ登録
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/04/02 Ver 001 asMainから関数化 by 鈴木
'*				: 2010/06/02 Ver 002 画面選択項目「出力区分」追加 by 樋野
'*				: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'*				: Rev 12.6.11 SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄのキー追加対応 by 酒匂
'************************************************************************
	Dim xSql
	
On Error Resume Next
	
	afInsertWorkData = False
	
	'-----------------------------------------------
	' ワークデータ登録
	'-----------------------------------------------
	xSql = ""
	xSql = xSql & "INSERT INTO SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ "
	xSql = xSql & "     ( SESSIONID"
	xSql = xSql & "     , 作成日時"
	xSql = xSql & "     , 業者食材CD"
	xSql = xSql & "     , 業者食材名称"
	xSql = xSql & "     , 規格"
	xSql = xSql & "     , 発注入数"
	xSql = xSql & "     , 発注単位名称"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 企業略称"
	xSql = xSql & "     , 店舗CD"
	xSql = xSql & "     , 店舗名称"
	xSql = xSql & "     , 大分類CD"
	xSql = xSql & "     , 大分類名称"
	xSql = xSql & "     , 棚番"
	xSql = xSql & "     , ﾛｹｰｼｮﾝ名称"
	xSql = xSql & "     , 棚番表示順"
	xSql = xSql & "     , ﾛｹｰｼｮﾝ区分"
	xSql = xSql & "     , 出荷数量"
	xSql = xSql & "     , 総合計"
	xSql = xSql & "     , 納品日"
	xSql = xSql & "     ) "
	'============= ↓ SELECT句 ↓ =============
	xSql = xSql & "SELECT '" & Session.SessionID & "'"
	xSql = xSql & "     , '" & apstrSysDate & "'"
	xSql = xSql & "     , S_入出荷予定伝票MF.業者食材CD"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称        ELSE 新業者食材名称        END, 'マスタ設定が存在しません') AS 業者食材名称"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 規格                ELSE 新規格                END, '****') AS 規格"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数            ELSE 新発注入数            END, 1) AS 発注入数"
	xSql = xSql & "     , IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END, '****') AS 発注単位名称"
	'表示条件が"店舗別"以外かつ出力区分が"全企業"の場合以外の場合は企業項目を登録する
	If ((apintReqDisp <> 0) And (apintReqOutput = 2)) = False Then
		xSql = xSql & "     , S_入出荷予定伝票HF.企業CD"
		xSql = xSql & "     , 企業略称"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
	End If
	'表示条件が"店舗別"または出力区分が"店舗単位"の場合に店舗項目を登録する
	If (apintReqDisp = 0) Or (apintReqOutput = 1) Then
		xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
	End If
	'表示条件が"分類別"の場合に大分類項目を登録する
	If (apintReqDisp = 2) Then
		xSql = xSql & "     , ISNULL(VM_企業店舗食材.大分類CD,0)"
		xSql = xSql & "     , ISNULL(M_大分類.大分類名称, '')"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
	End If
	'ロケーション区分が"非表示"以外の場合にロケーション項目を登録する
	If (apintReqRdoLocation <> 0) Then
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.棚番 Is Null       THEN 0          ELSE M_ﾛｹｰｼｮﾝ.棚番 END"
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 Is Null THEN '設定無し' ELSE M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称 END"
		xSql = xSql & "     , CASE WHEN M_ﾛｹｰｼｮﾝ.表示順 Is Null     THEN 99999      ELSE M_ﾛｹｰｼｮﾝ.表示順 END"
	Else
		xSql = xSql & "     , 0"
		xSql = xSql & "     , ''"
		xSql = xSql & "     , 0"
	End If
	xSql = xSql & "     , " & apintReqRdoLocation
	xSql = xSql & "     , round("
	xSql = xSql & "        SUM(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1 "'返品伝票時は数量をマイナス
	xSql = xSql & "                THEN -1 * S_入出荷予定伝票MF.出荷数量 "
	xSql = xSql & "                ELSE S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "            END) "
	if apintReqRdoTani = 1 then '発注単位の場合は発注入数で割る
		xSql = xSql & "    /IsNull(CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END, 1) "
	end if
	xSql = xSql & "       ,3)"
	xSql = xSql & "     AS 出荷数量"
	xSql = xSql & "     , 0"
	If apintReqShitei = 0 Then
		xSql = xSql & " , S_入出荷予定伝票HF.発注日"
	else
		xSql = xSql & " , S_入出荷予定伝票HF.仕入日"
	end if
	'============= ↓ FROM句 ↓ =============
	xSql = xSql & "  FROM (SELECT *"
	xSql = xSql & "          FROM S_入出荷予定伝票HF"
	xSql = xSql & "         WHERE S_入出荷予定伝票HF.仕入先CD       = " & aplngShiireCd
	xSql = xSql & "           AND S_入出荷予定伝票HF.仕入先営業所CD = " & aplngEigyoCD
	If apstrReqSelKigyo <> "NOSELECT" Then
		xSql = xSql & "           AND S_入出荷予定伝票HF.企業CD = " & apstrReqSelKigyo
	End If
	If apintReqShitei = 0 Then
		xSql = xSql & "           AND S_入出荷予定伝票HF.発注日 >= '" & apstrReqDate & "'"
		xSql = xSql & "           AND S_入出荷予定伝票HF.発注日 <= '" & apstrReqDateTo & "'"
	Else
		xSql = xSql & "           AND S_入出荷予定伝票HF.仕入日 >= '" & apstrReqDate & "'"
		xSql = xSql & "           AND S_入出荷予定伝票HF.仕入日 <= '" & apstrReqDateTo & "'"
	End If
	xSql = xSql & "       ) S_入出荷予定伝票HF"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       S_入出荷予定伝票MF"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD       = S_入出荷予定伝票MF.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.企業伝票番号 = S_入出荷予定伝票MF.企業伝票番号"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       VM_企業店舗食材"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD     = VM_企業店舗食材.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD     = VM_企業店舗食材.店舗CD"
	xSql = xSql & "   AND S_入出荷予定伝票MF.企業食材CD = VM_企業店舗食材.企業食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾛｹｰｼｮﾝ設定"
	xSql = xSql & "    ON S_入出荷予定伝票HF.仕入先CD = M_ﾛｹｰｼｮﾝ設定.仕入先CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.仕入先営業所CD = M_ﾛｹｰｼｮﾝ設定.営業所CD"
	xSql = xSql & "   AND CASE WHEN VM_企業店舗食材.新仕入先開始日 >= S_入出荷予定伝票HF.発注日"
	xSql = xSql & "            THEN VM_企業店舗食材.業者食材CD"
	xSql = xSql & "            ELSE VM_企業店舗食材.新業者食材CD"
	xSql = xSql & "        END = M_ﾛｹｰｼｮﾝ設定.業者食材CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_ﾛｹｰｼｮﾝ"
	xSql = xSql & "    ON M_ﾛｹｰｼｮﾝ設定.仕入先CD = M_ﾛｹｰｼｮﾝ.仕入先CD"
	xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.営業所CD = M_ﾛｹｰｼｮﾝ.営業所CD"
	xSql = xSql & "   AND M_ﾛｹｰｼｮﾝ設定.棚番 = M_ﾛｹｰｼｮﾝ.棚番"
	
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_発注単位"
	if apintReqRdoTani = 0 then
		xSql = xSql & "    ON VM_企業店舗食材.単価単位 = W_発注単位.単位CD"
	else
		xSql = xSql & "    ON VM_企業店舗食材.発注単位 = W_発注単位.単位CD"	
	end if		
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_単位 W_新発注単位"
	if apintReqRdoTani = 0 then
		xSql = xSql & "    ON VM_企業店舗食材.新単価単位 = W_新発注単位.単位CD"
	else
		xSql = xSql & "    ON VM_企業店舗食材.新発注単位 = W_新発注単位.単位CD"	
	end if		
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_企業"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_企業.企業CD"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       M_店舗"
	xSql = xSql & "    ON S_入出荷予定伝票HF.企業CD = M_店舗.企業CD"
	xSql = xSql & "   AND S_入出荷予定伝票HF.店舗CD = M_店舗.店舗CD"
	If apintReqDisp = 2 Then
		'分類別
		xSql = xSql & " INNER JOIN"
		xSql = xSql & "       M_大分類"
		xSql = xSql & "    ON VM_企業店舗食材.大分類CD = M_大分類.大分類CD"
		xSql = xSql & "   AND VM_企業店舗食材.企業CD   = M_大分類.企業CD"
	End If
	'============= ↓ WHERE句 ↓ =============
	Select Case apstrReqSelLocation
		Case "NOSELECT"
		Case "99999"
			xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ設定.棚番 Is Null"
		Case Else
			xSql = xSql & " WHERE M_ﾛｹｰｼｮﾝ設定.棚番 = " & apstrReqSelLocation
	End Select
	'============= ↓ GROUP BY句 ↓ =============
	xSql = xSql & " GROUP BY"
	xSql = xSql & "       S_入出荷予定伝票MF.業者食材CD"
	If ((apintReqDisp <> 0) And (apintReqOutput = 2)) = False Then
		xSql = xSql & "     , S_入出荷予定伝票HF.企業CD"
		xSql = xSql & "     , 企業略称"
	End If
	If (apintReqDisp = 0) Or (apintReqOutput = 1) Then
		xSql = xSql & "     , S_入出荷予定伝票HF.店舗CD"
		xSql = xSql & "     , M_店舗.店舗名称"
	End If
	If (apintReqDisp = 2) Then
		xSql = xSql & "     , VM_企業店舗食材.大分類CD"
		xSql = xSql & "     , M_大分類.大分類名称"
	End If
	If (apintReqRdoLocation <> 0) Then
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.棚番"
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.ﾛｹｰｼｮﾝ名称"
		xSql = xSql & "     , M_ﾛｹｰｼｮﾝ.表示順"
	End If
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 業者食材名称 ELSE 新業者食材名称 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 規格 ELSE 新規格 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN 発注入数 ELSE 新発注入数 END"
	xSql = xSql & "     , CASE WHEN S_入出荷予定伝票HF.仕入日 < VM_企業店舗食材.新仕入先開始日 THEN W_発注単位.単位名称 ELSE W_新発注単位.単位名称 END"
	If apintReqShitei = 0 Then
		xSql = xSql & " , S_入出荷予定伝票HF.発注日"
	else
		xSql = xSql & " , S_入出荷予定伝票HF.仕入日"
	end if
	
	'出荷数量が0のデータは表示対象外
	xSql = xSql & " HAVING SUM(CASE WHEN S_入出荷予定伝票HF.伝票区分 = 1"
	xSql = xSql & "                 THEN -1 * S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "                 ELSE S_入出荷予定伝票MF.出荷数量"
	xSql = xSql & "             END) <> 0"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
		Exit Function
	End If
	
	
	'******* 進捗バー + 1 *******
	Call csSetPGSTATUS_Bar(1)
	
	
	'-----------------------------------------------
	' 総合計更新
	'-----------------------------------------------
	xSql = ""
	xSql = xSql & "UPDATE SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	xSql = xSql & "   SET 総合計 = WK_総合計.総合計"
	xSql = xSql & "  FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	xSql = xSql & "  LEFT JOIN"
	xSql = xSql & "       (SELECT 企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 業者食材CD"
	xSql = xSql & "             , 業者食材名称"
	xSql = xSql & "             , 規格"
	xSql = xSql & "             , 発注入数"
	xSql = xSql & "             , 発注単位名称"
	xSql = xSql & "             , 大分類CD"
	xSql = xSql & "             , 大分類名称"
	xSql = xSql & "             , SUM(出荷数量) AS 総合計"
	xSql = xSql & "             , 納品日"	
	xSql = xSql & "          FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	xSql = xSql & "         WHERE SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "           AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & "         GROUP BY"
	xSql = xSql & "               企業CD"
	xSql = xSql & "             , 店舗CD"
	xSql = xSql & "             , 業者食材CD"
	xSql = xSql & "             , 業者食材名称"
	xSql = xSql & "             , 規格"
	xSql = xSql & "             , 発注入数"
	xSql = xSql & "             , 発注単位名称"
	xSql = xSql & "             , 大分類CD"
	xSql = xSql & "             , 大分類名称"
	xSql = xSql & "             , 納品日"	
	xSql = xSql & "       ) WK_総合計"
	xSql = xSql & "    ON SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.企業CD       = WK_総合計.企業CD"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.店舗CD       = WK_総合計.店舗CD"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.業者食材CD   = WK_総合計.業者食材CD"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.業者食材名称 = WK_総合計.業者食材名称"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.規格         = WK_総合計.規格"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.発注入数     = WK_総合計.発注入数"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.発注単位名称 = WK_総合計.発注単位名称"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.大分類CD     = WK_総合計.大分類CD"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.大分類名称   = WK_総合計.大分類名称"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.納品日 = WK_総合計.納品日"
	xSql = xSql & " WHERE SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.SESSIONID = '" & Session.SessionID & "'"
	xSql = xSql & "   AND SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ.作成日時  = '" & apstrSysDate & "'"
	'SQL実行
	objConn.execute xSql
	If err <> 0 Then
		apintErrCd = 99
		Call csOutputLogTxt(err.number, "afInsertWorkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
		Exit Function
	End If
	
	
	'正常終了
	afInsertWorkData = True
End Function

Function afGetLblNouhinbiDate()
'************************************************************************
'*  関数名		: Function afGetLblNouhinbiDate()
'*  機能概要	: 納品日ラベル取得
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		: 
'*	更新履歴	: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xTemp
	Dim xResult
	
	afGetLblNouhinbiDate = False
	
	'M_部門検索
	xSql = ""
	xSql = xSql & "SELECT 置換ﾗﾍﾞﾙ"
	xSql = xSql & "  FROM MNT_特別ﾗﾍﾞﾙ置換"
	xSql = xSql & " WHERE 企業区分=2"
	xSql = xSql & "   AND 企業CD=" & SESSION("WK_ComCD")
	xSql = xSql & "   AND 元ﾗﾍﾞﾙ='納品日'"
	'SQL実行
	Select Case cfGetSearchData(xSql, xTemp, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetLblNouhinbiDate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error", SESSION("PROCID"))
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apstrLblNouhinbiDate = "納品日"
		Case SQL_SUCCESS
			apstrLblNouhinbiDate = xTemp
	End Select
	
	'正常終了
	afGetLblNouhinbiDate = True
	
End Function

Function afOpenRpt()
'************************************************************************
'*  関数名		: Function afOpenRpt() 
'*  版数		: 002
'*  機能概要	: レポート表示
'*  引数		: 無し
'*  戻り値		: True:成功 False:失敗
'*  備考		:
'*  更新履歴	: 2010/04/02 Ver 001 asMainから関数化、SVF化 by 鈴木
'*				: 2010/06/02 Ver 002 画面選択項目「出力区分」追加 by 樋野
'*				: 2011/10/13 Rev 11.10.13 日付範囲指定、表示単位の追加 by 酒匂
'*				: Rev 12.6.11 【案件No.369】[商奉行] 特別ﾗﾍﾞﾙ置換マスタ対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xSqlOrderLocation
	Dim xobjSvf

On Error Resume Next
	
	afOpenRpt = False
	
	'ORDER句用変数設定 - ロケーション
	xSqlOrderLocation = ""
	If apintReqRdoLocation = 1 Then
		xSqlOrderLocation = ", 棚番表示順, 棚番"
	End If
	
	'抽出SQL作成
	xSql = ""
	xSql = xSql & "SELECT *"
	'改ページキーの設定
	If apintReqDisp = 0 Then
		'表示条件が"店舗別"の場合
		xSql = xSql & ", 納品日 AS 改ページキー"
	Else
		'表示条件が"店舗別"以外の場合
		Select Case apintReqOutput 
			Case 0
				'出力単位が"企業単位"の場合
				xSql = xSql & ", 納品日 + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8)  AS 改ページキー"
			Case 1
				'出力単位が"店舗単位"の場合
				xSql = xSql & ", 納品日 + RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) + RIGHT('0000' + CONVERT(Varchar,店舗CD), 4) AS 改ページキー"
			Case 2
				'出力単位が"全企業"の場合
				xSql = xSql & ", 納品日 AS 改ページキー"
		End Select
	End If
	xSql = xSql & "," & apintReqOutput & " AS 出力区分"
	If apintReqDisp = 0 Then
		If apstrReqSelKigyo = "NOSELECT" Then
			xSql = xSql & ",1 AS 企業計出力ﾌﾗｸﾞ"
		Else
			xSql = xSql & ",0 AS 企業計出力ﾌﾗｸﾞ"
		End If
	End If
	xSql = xSql & "," & apintReqRdoTani & " as 表示単位 "
	xSql = xSql & ", left(納品日,4)+'年'+substring(納品日,6,2)+'月'+substring(納品日,9,2)+'日('+left(datename(weekday,cast(納品日 as datetime)),1)+')' as 表示日付"
	xSql = xSql & "  FROM SVJ_ﾋﾟｯｷﾝｸﾞﾘｽﾄ"
	xSql = xSql & " WHERE SESSIONID = '" & SESSION.SessionID & "'"
	xSql = xSql & "   AND 作成日時  = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY 改ページキー"
	Select Case apintReqDisp
		Case 0	'表示条件 - 店舗別
			xSql = xSql & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称, 企業CD, 店舗CD"
		Case 1	'表示条件 - 食材別
			xSql = xSql & ", 企業CD, 店舗CD" & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称"
		Case 2	'表示条件 - 分類別
			xSql = xSql & ", 企業CD" & xSqlOrderLocation & ", 大分類CD, 業者食材CD, 業者食材名称, 規格, 発注入数, 発注単位名称"
	End Select
	
	'帳票データの存在チェック
	Select Case csIsReportDataExist(xSql, False)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gjr110")
			apintErrCd = 99
			Exit Function
		Case SQL_DATA_NONE
			apintErrCd = 1
			Exit Function
	End Select
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	Select Case apintReqDisp
		Case 0
			xobjSvf.pLayoutFileName = "gjr110_1.xml"
		Case 1
			xobjSvf.pLayoutFileName = "gjr110_2.xml"
			If apintReqRdoLocation = 2 Then
				xobjSvf.pLayoutFileName = "gjr110_4.xml"
			End If
		Case 2
			xobjSvf.pLayoutFileName = "gjr110_3.xml"
			If apintReqRdoLocation = 2 Then
				xobjSvf.pLayoutFileName = "gjr110_5.xml"
			End If
	End Select
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	'直接設定
	'xobjSvf.AddItemAssign "表示日付" , Format(apstrReqDate, "yyyy年mm月dd日") & "(" & WeekdayName(Weekday(apstrReqDate),1) & ")"
	If apintReqShitei = 0 Then
		xobjSvf.AddItemAssign "Text日付" , "発注日"
	Else
		xobjSvf.AddItemAssign "Text日付" , apstrLblNouhinbiDate
	End If
	
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
		
	'******* 進捗バー 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%	
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.ajPrebSubmit();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	
	afOpenRpt = True
End Function
%>


<%
Sub asErrorHTML()
'************************************************************************
'*  関数名		: Sub asErrorHTML() 
'*  版数		: 001
'*  機能概要	: エラーのHTML文作成
'*  引数		: 無し
'*  戻り値		: 無し
'*  備考		:
'*  更新履歴	: 2002/10/02 Ver 001 新規作成 by 宮城
'************************************************************************
	Dim xMsg
	
	Select Case apintErrCd
		Case 1
			xMsg = "検索データはありませんでした"
		Case 99
			xMsg = "処理がタイムアウトになりました。時間をおいて再度実行してください"
	End Select
	
	'操作監視履歴(検索終了)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(False, apstrSysDate)
	End If
	
	'******* 進捗 終了 *******
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()	

%>
<body onload="ajPrevOn();">
<table width="100%" height="100%" BORDER="0" CELLSPACING="0" CELLPADDING="0">
<tr align="center">
	<td nowrap align="center">
		<font color="red"><strong><%= xMsg%></strong></font>
	</td>
</tr>
</table>
</body>
</html>
<%
End Sub
%>
