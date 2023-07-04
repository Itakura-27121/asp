<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : 請求書のプレビュー画面を表示
'*  備考            :
'*  更新履歴        : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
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
Const ZER_SHOZAI1	= 1	'請求元住所１
Const ZER_SHOZAI2	= 2	'請求元住所２
Const ZER_TEL		= 3	'請求元電話番号
Const ZER_FAX		= 4	'請求元FAX番号
Const ZER_MEISHOU	= 5	'請求元名称
Const ZER_GINKOU	= 6	'振込先銀行
Const ZER_SITEN		= 7	'振込先支店
Const ZER_SYUBETU	= 8	'振込先種別
Const ZER_KOUZA		= 9	'振込口座
' agZeeData用INDEX
Const ZEE_SEIKYUCD		= 0	'請求書番号
Const ZEE_YUUBIN		= 1	'請求先郵便番号
Const ZEE_SHOZAI1		= 2	'請求先住所１
Const ZEE_SHOZAI2		= 3	'請求先住所２
Const ZEE_TEL			= 4	'請求先電話番号
Const ZEE_FAX			= 5	'請求先FAX番号
Const ZEE_MEISHOU		= 6	'請求先名称
Const ZEE_SHIIREZEITANI	= 7	'仕入消費税単位
Const ZEE_SEIKYUZEITANI	= 8	'請求消費税単位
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
Const KINGAKU_FCSIMEBI	= 9		'M_FC管理.締日
Const KINGAKU_SIMEBIRPT	= 10	'請求締日レポート用文字列
Const KINGAKU_SABIKI	= 11	'差引繰越金額
Const KINGAKU_SEIKYUKEI	= 12	'今回請求額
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
Dim agstrSeikyuYM		'請求年月
Dim agSyuturyokuTani	'出力単位
Dim agintDenpyoTani		'伝票出力単位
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

'請求書レポート発行用のワーク作成で使用する定数・変数
'(afCreateWkData,afInsertGokeiData,afInsertBlankData,afInsertBlankLine等)
Const MAX_GYOSUU = 44	'レポート1ページでの行数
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

Dim apDenpyoNum(12)		'伝票枚数
Dim apKingaku(12)		'金額
Dim apShohizei(12)		'消費税
Dim apZeikomi(12)		'税込金額
Dim apCommonSql			'SQL文（共通部分）

	call asMain()
	
sub asMain
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xFlgReView
	xFlgReView = False
	
	'セッションチェック
	if not cfSessionChk then exit sub
	
	' Request変数取得
	agstrHidDateTime = Request("hidDateTime")
	agintHakkoKbn = afGetRequestInt("hidHakkoKbn", 0, 1)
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
	<input type="hidden" name="hidDenpyoTani" value="<% =agintDenpyoTani %>">
</form>
<%
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	' 再プレビュー時はワークを流用する
	if xFlgReView then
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
	' ワークから対象請求番号と、出力単位,改頁Key を取得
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
	
	' ワーク作成
	if Not(afCreateWkData) then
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
	call cfCloseDatabase
	
	' レポート表示
	if Not(afOpenRpt) then
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(True,agstrSystemDate)
		end if
		exit sub
	end if
	
End Sub


function afOpenRpt()
'************************************************************************
'*  関数名      : function afOpenRpt()
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql

On Error Resume Next
	
	afOpenRpt = false
	
'	xSql = "SELECT * FROM SVO_FC請求書発行 WITH (NOLOCK)"
	xSql = "SELECT *"
	xSql = xSql & ",CASE 店舗CD WHEN 0 THEN 99999 ELSE 店舗CD END AS Order1"
	xSql = xSql & ",CASE 仕入先CD WHEN 0 THEN 99999999 ELSE 仕入先CD END AS Order2"
	xSql = xSql & ",CASE 日付 WHEN '' THEN '9999/99/99' ELSE 日付 END AS Order3"
	xSql = xSql & ",CASE 伝票番号 WHEN -1 THEN 99999999 ELSE 伝票番号 END AS Order4"
	xSql = xSql & ",CASE 行番号 WHEN -1 THEN 99999 ELSE 行番号 END AS Order5"
	xSql = xSql & " FROM SVO_FC請求書発行 WITH (NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
'	xSql = xSql & " ORDER BY 請求書番号,表示順"
	xSql = xSql & " ORDER BY 請求書番号,Order1,Order2,Order3,Order4,Order5"
'DEBUG用
'Response.Write vbCRLF & "<br>forReport<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	'SVF作成
	'★★★★ここから★★★★★
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票エンジンのオブジェクト生成
	Set xobjSvf = New SvfAccessor
	'XML指定
	if agintDenpyoTani = 0 then
		'伝票出力単位:明細
		xobjSvf.pLayoutFileName = "gor010_1.xml"
	else
		'伝票出力単位:伝票or合計のみ
		xobjSvf.pLayoutFileName = "gor010_2.xml"
	end if
	
	'データ抽出SQL
	xobjSvf.pSql = xSql
	'出力形式(ページ,日付,時間)
	xobjSvf.SetFormat Request("hidPage"), Request("hidDate"), Request("hidTime")
	
	'帳票出力処理実行
	fName = xobjSvf.Execute()
	bRunSuccess = (fName <> "")
	iWhichRpt = CInt(Request.QueryString("cboReport"))
	
	'オブジェクトの破棄
	Set xobjSvf = Nothing
	
	'操作監視履歴(検索終了)
	If (bRunSuccess And PG_KANSHI="ON") Then
		Call cfSrchWriteEndLog(True, agstrSystemDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script language="javascript">
<!--
	asEnableButtons();
	frmPreview.hidDenpyoTani.value = <% =agintDenpyoTani %>;
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(True,"afPreview();")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	'★★★★ここまで★★★★★
	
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim aplngSeikyuNoTbl()	'請求書番号格納テーブル(OUT)
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
Dim xIdx		'一時INDEX
	
	afGetWkData = false
	
	xSql = "SELECT 請求書番号,出力単位,改頁Key,請求年月"
	xSql = xSql & " FROM SVO_FC請求書再発行"
	xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "'"
	xSql = xSql & " AND 作成日時='" & agstrHidDateTime & "'"
	xSql = xSql & " AND 出力区分=1"
	
	select case cfMkArraySearchData(xSql,xRecCont,aplngSeikyuNoTbl,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1004)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2004)
		exit function
	end select
	
	ReDim agSeikyuNoList(UBound(aplngSeikyuNoTbl,2))
	ReDim agSeikyuYMList(UBound(aplngSeikyuNoTbl,2))
	for xIdx=0 to UBound(aplngSeikyuNoTbl,2)
		agstrSeikyuNo = agstrSeikyuNo & aplngSeikyuNoTbl(0,xIdx) & ","
		agSeikyuNoList(xIdx) = aplngSeikyuNoTbl(0,xIdx)
		agSeikyuYMList(xIdx) = aplngSeikyuNoTbl(3,xIdx)
	next
	'最終文字のカット
	agstrSeikyuNo = left(agstrSeikyuNo,len(agstrSeikyuNo)-1)
	
	'出力単位
	agSyuturyokuTani = CInt(aplngSeikyuNoTbl(1,0))
	'合計出力単位（日付）
	agintGokeiHiduke = agSyuturyokuTani Mod 2
	'合計出力単位（仕入先）
	agintGokeiShiire = agSyuturyokuTani \ 2 Mod 2
	'合計出力単位（店舗）
	agintGokeiTenpo = agSyuturyokuTani \ 4 Mod 2
	'伝票出力単位
	agintDenpyoTani = agSyuturyokuTani \ 8 Mod 3
	'改頁Key
	agPageKey = CInt(aplngSeikyuNoTbl(2,0))
	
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetZerData = false
	
	xSql = "SELECT 所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,企業名称,銀行名,支店名,預金種別,口座番号"
	xSql = xSql & " FROM M_企業"
	xSql = xSql & " LEFT JOIN M_銀行"
	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行.銀行CD"
	xSql = xSql & " LEFT JOIN M_銀行支店"
	xSql = xSql & " ON M_企業.取引銀行CD = M_銀行支店.銀行CD"
	xSql = xSql & " AND M_企業.取引銀行支店CD = M_銀行支店.銀行支店CD"
	xSql = xSql & " WHERE 企業CD = " & Session("wk_ComCD")
	
'DEBUG用
'Response.Write vbCRLF & "<br>ZerData<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agZerData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1005)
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql		'SQL文
Dim xRecCont	'処理レコード数
	
	afGetZeeData = false
	
	xSql = "SELECT O_FC請求書.請求書番号"
	xSql = xSql & ",ISNULL(W_FC管理.請求先郵便番号, W_企業.所在地郵便番号) AS 請求先郵便番号"
	xSql = xSql & ",CASE WHEN W_FC管理.請求先郵便番号 IS NULL THEN W_企業.所在地1 ELSE W_FC管理.請求先住所１ END AS 請求先住所１"
	xSql = xSql & ",CASE WHEN W_FC管理.請求先郵便番号 IS NULL THEN W_企業.所在地2 ELSE W_FC管理.請求先住所２ END AS 請求先住所２"
	xSql = xSql & ",ISNULL(W_FC管理.請求先電話番号, W_企業.電話番号) AS 請求先電話番号"
	xSql = xSql & ",CASE WHEN W_FC管理.請求先電話番号 IS NULL THEN W_企業.FAX番号 ELSE W_FC管理.請求先FAX END AS 請求先FAX番号"
	xSql = xSql & ",ISNULL(W_FC管理.請求書名称, W_企業.企業名称) AS 請求先名称"
	xSql = xSql & ",ISNULL(W_FC管理.仕入消費税単位, 0)"
	xSql = xSql & ",ISNULL(W_FC管理.請求消費税単位, 0)"
	xSql = xSql & " FROM O_FC請求書"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,所在地郵便番号,所在地1,所在地2,電話番号,FAX番号,企業名称 FROM M_企業) W_企業"
	xSql = xSql & " ON O_FC請求書.[FCｵｰﾅｰ企業CD] = W_企業.企業CD"
	xSql = xSql & " LEFT JOIN (SELECT [FCｵｰﾅｰ企業CD]"
	xSql = xSql & ",CASE 請求先郵便番号 WHEN '' THEN NULL ELSE 請求先郵便番号 END AS 請求先郵便番号"
	xSql = xSql & ",CASE 請求先住所１ WHEN '' THEN NULL ELSE 請求先住所１ END AS 請求先住所１"
	xSql = xSql & ",CASE 請求先住所２ WHEN '' THEN NULL ELSE 請求先住所２ END AS 請求先住所２"
	xSql = xSql & ",CASE 請求先電話番号 WHEN '' THEN NULL ELSE 請求先電話番号 END AS 請求先電話番号"
	xSql = xSql & ",CASE 請求先FAX番号 WHEN '' THEN NULL ELSE 請求先FAX番号 END AS 請求先FAX"
	xSql = xSql & ",CASE 請求書名称 WHEN '' THEN NULL ELSE 請求書名称 END AS 請求書名称"
	xSql = xSql & ",仕入消費税単位"
	xSql = xSql & ",請求消費税単位"
	xSql = xSql & " FROM M_FC管理 WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & ") W_FC管理"
	xSql = xSql & " ON O_FC請求書.[FCｵｰﾅｰ企業CD] = W_FC管理.[FCｵｰﾅｰ企業CD]"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND (O_FC請求書.請求書番号 IN (" & agstrSeikyuNo & "))"
	
'DEBUG用
'Response.Write vbCRLF & "ZeeData<textarea name=""xSql"" cols=""120"" rows=""14"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agZeeData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1006)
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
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
	
	xSql = "SELECT 請求書番号,請求締日,O_FC請求書.[FCｵｰﾅｰ企業CD],前回残高,今回請求金額,今回請求消費税額,FC締日"
	xSql = xSql & " FROM O_FC請求書"
	xSql = xSql & " LEFT JOIN (SELECT [FCｵｰﾅｰ企業CD],締日 AS FC締日 FROM M_FC管理 WHERE 企業CD = " & Session("wk_ComCD")
	xSql = xSql & ") AS W_FC管理"
	xSql = xSql & " ON O_FC請求書.[FCｵｰﾅｰ企業CD] = W_FC管理.[FCｵｰﾅｰ企業CD]"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND O_FC請求書.請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " GROUP BY 請求書番号,請求締日,O_FC請求書.[FCｵｰﾅｰ企業CD],前回残高,今回請求金額,今回請求消費税額,FC締日"
'DEBUG用
'Response.Write vbCRLF & "Kingaku<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,xTempTbl1,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1007)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2007)
		exit function
	case SQL_SUCCESS
		ReDim Preserve agKingakuData(12, UBound(xTempTbl1,2))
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
				exit function
			case SQL_DATA_NONE
			'データ無し処理
				'asHTMLComment(xSql)
				call asDisplayMsg(2008)
				exit function
			case SQL_SUCCESS
			end select
			'差引繰越金額=前回請求金額-入金額-調整額
			xSabikiKurikosi = CLng(xTempTbl1(3,xIdx2)) - CLng(xTempTbl2(0,0)) - CLng(xTempTbl2(1,0)) - CLng(xTempTbl2(2,0))
			'今回請求額=差引繰越金額+今回税抜請求金額+今回消費税額
			xSeikyuGokei = xSabikiKurikosi + CLng(xTempTbl1(4,xIdx2)) + CLng(xTempTbl1(5,xIdx2))
			
			'agKingakuDataに格納
			agKingakuData(KINGAKU_SEIKYUCD, xIdx2) = xTempTbl1(0,xIdx2)								'請求書番号
			agKingakuData(KINGAKU_SIMEBI, xIdx2) = xTempTbl1(1,xIdx2)								'請求締日
			agKingakuData(KINGAKU_ZEECD, xIdx2) = xTempTbl1(2,xIdx2)								'請求先企業CD
			agKingakuData(KINGAKU_ZENKAI, xIdx2) = xTempTbl1(3,xIdx2)								'前回請求額
			agKingakuData(KINGAKU_NYUKIN, xIdx2) = (CLng(xTempTbl2(0,0)) + CLng(xTempTbl2(1,0)))	'入金額
			agKingakuData(KINGAKU_CHOSEI, xIdx2) = CLng(xTempTbl2(2,0))								'調整額
			agKingakuData(KINGAKU_KONKAI, xIdx2) = xTempTbl1(4,xIdx2)								'今回請求額
			agKingakuData(KINGAKU_KONZEI, xIdx2) = xTempTbl1(5,xIdx2)								'今回請求消費税額
			agKingakuData(KINGAKU_ZENSIMEBI, xIdx2) = xStartDay										'前回締日
			agKingakuData(KINGAKU_FCSIMEBI, xIdx2) = xTempTbl1(6,xIdx2)								'M_FC管理.締日
																									'請求締日レポート用文字列
			agKingakuData(KINGAKU_SIMEBIRPT,xIdx2) _
				= "（御請求締日：" & Left(xEndDay,4) & "年" & Mid(xEndDay,6,2) & "月" & Right(xEndDay,2) & "日）"
			agKingakuData(KINGAKU_SABIKI,xIdx2) = xSabikiKurikosi									'差引繰越金額
			agKingakuData(KINGAKU_SEIKYUKEI,xIdx2) = xSeikyuGokei									'今回請求額
		next
	end select
	
	afGetKingakuData = true
	
end function


function afGetGokeiData
'************************************************************************
'*  関数名      : function afGetGokeiData()
'*  版数        : 001
'*  機能概要    : O_FC請求書明細から合計データを取得
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/26 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
	afGetGokeiData = False
	
	xSql = "SELECT 請求書番号,店舗CD,仕入先CD,日付,行番号,請求金額,消費税,明細区分"
	xSql = xSql & " FROM O_FC請求書明細"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書明細.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " AND 合計区分 = 1 AND 請求区分=0"
	xSql = xSql & " ORDER BY O_FC請求書明細.店舗CD,日付"
	
'DEBUG用
'Response.Write vbCRLF & "仕入消費税<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,agShiireZeiCount,agShiireZeiData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1009)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		agShiireZeiCount = 0
		'asHTMLComment(xSql)
		'call asDisplayMsg(2009)
		'exit function
	end select
	
	xSql = "SELECT 請求書番号,店舗CD,日付,行番号,請求項目,請求金額,消費税,明細区分"
	xSql = xSql & " FROM O_FC請求書明細"
	xSql = xSql & " "
	xSql = xSql & "WHERE O_FC請求書明細.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND 請求書番号 IN (" & agstrSeikyuNo & ")"
	xSql = xSql & " AND 合計区分 = 1 AND 請求区分=1"
	xSql = xSql & " ORDER BY O_FC請求書明細.店舗CD,日付"
	
'DEBUG用
'Response.Write vbCRLF & "請求合計<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	
	select case cfMkArraySearchData(xSql,xRecCont,agSeikyuGokeiData,False)
	case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		call asDisplayMsg(1010)
		exit function
	case SQL_DATA_NONE
	'データ無し処理
		'asHTMLComment(xSql)
		call asDisplayMsg(2010)
		exit function
	end select
	
	afGetGokeiData = True
	
end function


function afCreateWkData
'************************************************************************
'*  関数名      : function afCreateWkData()
'*  版数        : 001
'*  機能概要    : 請求書レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xIdx			'一時INDEX
Dim xSeikyuNo		'請求書番号
	
	afCreateWkData = false
	
	Server.ScriptTimeout = 300
	
	for xIdx=0 to UBound(agSeikyuNoList)
		xSeikyuNo = CLng(agSeikyuNoList(xIdx))
		agstrSeikyuYM = agSeikyuYMList(xIdx)	'請求年月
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim apintPageNyukin		'入金改頁
Dim apintPageTenpo		'店舗改頁
Dim apintPageSiiresaki	'仕入先改頁
Dim apintPageSaisyukei	'最終計改頁

Dim apFCZerCd	'請求元企業CD
Dim apFCZeeCd	'FCｵｰﾅｰ企業CD
Dim apSimebi	'請求締日
Dim apYYYYMM	'請求年月
Dim apZenSimebi	'前回締日
Dim apFCShime	'FC締日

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

Dim xSql				'SQL文
Dim xDenpyoCommonSql	'SQL文
Dim xRecCont			'処理レコード数
Dim xNyukinData()		'入金データテーブル
Dim xTenpoShiireData()	'店舗-仕入先データテーブル
Dim xMeisaiKeyData()	'対象明細のキーと順序データテーブル
Dim xDenpyoKeyList()	'仕入伝票キーリスト（明細表示用）
Dim xMeisaiData()		'明細データテーブル
Dim xIdx			'一時INDEX
Dim xIdx2			'一時INDEX
Dim xZeeIdx			'一時INDEX
Dim xKingakuIdx		'一時INDEX
Dim xDenpyoKeyIdx	'一時INDEX
Dim xMeisaiIdx		'一時INDEX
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

Dim xFlgUpdateGroup		'グループ更新
Dim xFlgUpdateHiduke	'日付グループ更新
Dim xFlgUpdateShiireCd	'仕入先CDグループ更新
Dim xFlgUpdateTenpoCd	'店舗CDグループ更新
Dim xHeaderline			'一時行数(グループヘッダ用)
Dim xFlgNewLine			'行挿入フラグ
Dim xFlgNewPage			'改頁フラグ
Dim xIntCheck			'グループヘッダ行位置確認
	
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
	'★請求書固定値を求める
	apFCZerCd = Session("wk_ComCD")
	apFCZeeCd = agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
	apSimebi = agKingakuData(KINGAKU_SIMEBI,xKingakuIdx)
	apYYYYMM = Left(apSimebi,7)
	apZenSimebi = agKingakuData(KINGAKU_ZENSIMEBI,xKingakuIdx)
	apFCShime = CInt(agKingakuData(KINGAKU_FCSIMEBI,xKingakuIdx))
	apintPageNyukin = agPageKey Mod 2
	apintPageTenpo = agPageKey \ 2 Mod 2
	apintPageSiiresaki = agPageKey \ 4 Mod 2
	apintPageSaisyukei = agPageKey \ 8 Mod 2
	'★★★★★★★★★★
	'★SQL共通部分
	Call asGetCommonInsertSql(apSeikyuNo,xZeeIdx,xKingakuIdx)
	'★★★★★★★★★★
	'★変数初期化
	for xIdx = 0 to 12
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
	xDenpyoKeyIdx = 0
	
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
			apKingaku(KEY_NYUKIN) = apKingaku(KEY_NYUKIN) + xKingaku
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
		if Not(afInsertGokeiData(0,"",0,"",xGyosuu,"【入金合計】",KEY_NYUKIN)) Then
			Call asDisplayMsg(1013)
			Exit Function
		End If
		
		If apintPageNyukin = 1 Then
			'入金改頁
			If Not(afInsertBlankData(0,0,xGyosuu)) Then
				Call asDisplayMsg(1014)
				Exit Function
			End If
		else
			If Not(afInsertBlankLine(0,0,xGyosuu)) Then
				Call asDisplayMsg(1015)
				Exit Function
			End If
		End If
		'☆☆☆　Satus表示　☆☆☆☆
			call csSetPGSTATUS_Bar(1)
		'☆☆☆　Satus表示　☆☆☆☆
	End Select
	
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'☆　　　　　　　　　仕入明細データと請求明細データ　　　　　　　　　☆
	'☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆☆
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ 対象店舗と仕入先データ取得
	'SQL文作成
	xSql = "SELECT W_対象店舗.企業CD,W_対象店舗.店舗CD,TenpoType,M_企業仕入先.仕入先CD,IsNull(締日,0)"
	xSql = xSql & " FROM ("
	xSql = xSql & "  SELECT 企業CD,0 AS TenpoType,店舗CD FROM M_店舗"
	xSql = xSql & "  WHERE 企業CD=" & apFCZerCd & " AND FCｵｰﾅｰ企業CD = " & apFCZeeCd
	xSql = xSql & "  UNION"
	xSql = xSql & "  SELECT 企業CD,1 AS TenpoType,店舗CD FROM M_店舗"
	xSql = xSql & "  WHERE FCｻﾞｰ企業CD=" & apFCZerCd & " AND 企業CD = " & apFCZeeCd
	xSql = xSql & ") AS W_対象店舗"
	xSql = xSql & " LEFT JOIN M_店舗仕入先選択"
	xSql = xSql & " ON W_対象店舗.企業CD=M_店舗仕入先選択.企業CD AND W_対象店舗.店舗CD=M_店舗仕入先選択.店舗CD"
	xSql = xSql & " LEFT JOIN M_企業仕入先"
	xSql = xSql & " ON W_対象店舗.企業CD=M_企業仕入先.企業CD AND M_店舗仕入先選択.仕入先CD=M_企業仕入先.仕入先CD"
	
'DEBUG用
'Response.Write vbCRLF & "店舗-仕入先データ<textarea name=""xSql"" cols=""120"" rows=""6"">" & xSql & "</textarea>"
'Response.End
	
	Select Case cfMkArraySearchData(xSql,xRecCont,xTenpoShiireData,False)
	Case SQL_NG
	'エラー時の処理
		asHTMLComment(xSql)
		Call asDisplayMsg(1020)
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
	'☆S_仕入伝票HF
		Select Case agintDenpyoTani
		Case 0,1	'伝票出力単位：明細,伝票
			xSql = "SELECT 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,企業伝票番号 AS PKey2,0 AS PKey3"
		'DEBUG用
		'	xSql = "SELECT TOP 1000 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,企業伝票番号 AS PKey2,0 AS PKey3"
		Case 2	'伝票出力単位：合計のみ
			xSql = "SELECT 1 AS MeisaiType,S_仕入伝票HF.企業CD AS PKey1,企業伝票番号 AS PKey2,'' AS PKey3"
		End Select
		xSql = xSql & ",S_仕入伝票HF.店舗CD AS 店舗CD,S_仕入伝票HF.仕入先CD AS 仕入先CD,精算仕入日 AS 日付,伝票区分 AS 区分"
		xSql = xSql & ",店舗名称,仕入先名称"
		xSql = xSql & ",店舗伝票外税対象金額,店舗伝票外税消費税金額,店舗伝票合計金額,'【伝票計】'"
		xSql = xSql & " FROM S_仕入伝票HF"
		xSql = xSql & " LEFT JOIN M_店舗 ON M_店舗.企業CD=S_仕入伝票HF.企業CD AND M_店舗.店舗CD=S_仕入伝票HF.店舗CD"
		xSql = xSql & " LEFT JOIN M_仕入先 ON M_仕入先.仕入先CD=S_仕入伝票HF.仕入先CD"
		xSql = xSql & " WHERE S_仕入伝票HF.伝票区分<>2 AND S_仕入伝票HF.支払区分=0"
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
	'☆O_FC請求書明細
		Select Case agintDenpyoTani
		Case 0,1	'伝票出力単位：明細,伝票
			xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細.企業CD AS PKey1,請求書番号 AS PKey2,行番号 AS PKey3"
			xSql = xSql & ",O_FC請求書明細.店舗CD AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
			xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			xSql = xSql & ",請求金額,消費税,0,請求項目"
		Case 2	'伝票出力単位：合計のみ
			xSql = xSql & "SELECT 2 AS MeisaiType,O_FC請求書明細.企業CD AS PKey1,請求書番号 AS PKey2,請求項目 AS PKey3"
			Select Case agSyuturyokuTani Mod 8
			Case 0,2	'日付合計:OFF	店舗合計:OFF
				xSql = xSql & ",99999 AS 店舗CD,999999999 AS 仕入先CD,'' AS 日付,明細区分 AS 区分"
				xSql = xSql & ",'' AS 店舗名称,'' AS 仕入先名称"
			Case 1,3	'日付合計:ON	店舗合計:OFF
				xSql = xSql & ",99999 AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
				xSql = xSql & ",'' AS 店舗名称,'' AS 仕入先名称"
			Case 4,6	'日付合計:OFF	店舗合計:ON
				xSql = xSql & ",O_FC請求書明細.店舗CD AS 店舗CD,999999999 AS 仕入先CD,'' AS 日付,明細区分 AS 区分"
				xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			Case 5,7	'日付合計:ON	店舗合計:ON
				xSql = xSql & ",O_FC請求書明細.店舗CD AS 店舗CD,999999999 AS 仕入先CD,日付,明細区分 AS 区分"
				xSql = xSql & ",店舗名称,'' AS 仕入先名称"
			End Select
			xSql = xSql & ",SUM(請求金額),SUM(消費税),0,請求項目"
		End Select
		xSql = xSql & " FROM O_FC請求書明細"
		xSql = xSql & " LEFT JOIN M_店舗"
		xSql = xSql & " ON M_店舗.店舗CD=(CASE WHEN O_FC請求書明細.店舗CD>9999 THEN 0 ELSE O_FC請求書明細.店舗CD END)"
		xSql = xSql & " WHERE O_FC請求書明細.企業CD=" & apFCZerCd
		For xIdx = 0 To UBound(xTenpoShiireData,2)
			If xIdx = 0 Then
				xSql = xSql & " AND ("
			Else
				xSql = xSql & " OR "
			End If
			xSql = xSql & "(M_店舗.企業CD=" & xTenpoShiireData(0, xIdx)
			xSql = xSql & " AND M_店舗.店舗CD=" & xTenpoShiireData(1, xIdx) & ")"
			If xIdx = UBound(xTenpoShiireData,2) Then
				xSql = xSql & " OR (O_FC請求書明細.店舗CD>9999))"
			End If
		Next
		xSql = xSql & " AND 請求書番号=" & apSeikyuNo
		xSql = xSql & " AND 合計区分=0 AND 請求区分=1"
		If agintDenpyoTani = 2 Then
			Select Case agSyuturyokuTani Mod 8
			Case 0,2	'日付合計:OFF	店舗合計:OFF
				xSql = xSql & " GROUP BY O_FC請求書明細.企業CD,請求書番号,請求項目,明細区分"
			Case 1,3	'日付合計:ON	店舗合計:OFF
				xSql = xSql & " GROUP BY O_FC請求書明細.企業CD,請求書番号,請求項目,明細区分,日付"
			Case 4,6	'日付合計:OFF	店舗合計:ON
				xSql = xSql & " GROUP BY O_FC請求書明細.企業CD,請求書番号,請求項目,明細区分,O_FC請求書明細.店舗CD,店舗名称"
			Case 5,7	'日付合計:ON	店舗合計:ON
				xSql = xSql & " GROUP BY O_FC請求書明細.企業CD,請求書番号,請求項目,明細区分,O_FC請求書明細.店舗CD,店舗名称,日付"
			End Select
		End If
	'☆ORDER BY
		Select Case agSyuturyokuTani Mod 8
		Case 0	'日付合計:OFF	仕入先合計:OFF	店舗合計:OFF
			xSql = xSql & " ORDER BY MeisaiType,日付,PKey2"
		Case 1	'日付合計:ON	仕入先合計:OFF	店舗合計:OFF
			xSql = xSql & " ORDER BY 日付,MeisaiType,PKey2"
		Case 2	'日付合計:OFF	仕入先合計:ON	店舗合計:OFF
			xSql = xSql & " ORDER BY 仕入先CD,MeisaiType,日付,PKey2"
		Case 3	'日付合計:ON	仕入先合計:ON	店舗合計:OFF
			xSql = xSql & " ORDER BY 仕入先CD,日付,MeisaiType,PKey2"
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
			For xIdx = 0 To UBound(xMeisaiKeyData,2)
				If agintDenpyoTani = 0 Then	'伝票出力単位：明細
					If CInt(xMeisaiKeyData(0, xIdx)) = 1 Then
						'仕入データ
						If xDenpyoKeyIdx = 0 Then
							xFlgUpdateGroup = False
						Else
							If agintGokeiTenpo = 0 or (CLng(xDenpyoKeyList(2, 0))=CLng(xMeisaiKeyData(4, xIdx))) Then
								If agintGokeiShiire = 0 or (CLng(xDenpyoKeyList(3, 0))=CLng(xMeisaiKeyData(5, xIdx))) Then
									If agintGokeiHiduke = 0 or (xDenpyoKeyList(4, 0)=xMeisaiKeyData(6, xIdx)) Then
										xFlgUpdateGroup = False
									Else
										xFlgUpdateGroup = True
									End If
								Else
									xFlgUpdateGroup = True
								End If
							Else
								xFlgUpdateGroup = True
							End If
						End If
					Else
						'請求データ
						xFlgUpdateGroup = True
					End If
					If xFlgUpdateGroup Then
						If xDenpyoKeyIdx > 0 Then
							xDenpyoCommonSql = "SELECT '" & CStr(Session.SessionID) & "','" & agstrSystemDate & "'," & apSeikyuNo
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_YUUBIN,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_SHOZAI1,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_SHOZAI2,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_TEL,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_FAX,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_MEISHOU,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_GINKOU,0) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_SITEN,0) & "'"
							if agZerData(ZER_SYUBETU,0) = "0" then
								xDenpyoCommonSql = xDenpyoCommonSql & ",'（普通）" & agZerData(ZER_KOUZA,0) & "'"
							elseif agZerData(ZER_SYUBETU,0) = "1" then
								xDenpyoCommonSql = xDenpyoCommonSql & ",'（当座）" & agZerData(ZER_KOUZA,0) & "'"
							else
								xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZerData(ZER_KOUZA,0) & "'"
							end if
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_YUUBIN,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_SHOZAI1,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_SHOZAI2,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_TEL,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_FAX,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agZeeData(ZEE_MEISHOU,xZeeIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & ",'" & agKingakuData(KINGAKU_SIMEBIRPT,xKingakuIdx) & "'"
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_ZENKAI,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_NYUKIN,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_CHOSEI,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_SABIKI,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_KONKAI,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_KONZEI,xKingakuIdx)
							xDenpyoCommonSql = xDenpyoCommonSql & "," & agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx)
							
							xSql = "INSERT INTO SVO_FC請求書発行"
							For xIdx2 = 0 To xDenpyoKeyIdx - 1
								If xIdx2 <> 0 Then
									xSql = xSql & " UNION"
								End If
								xSql = xSql & " " & xDenpyoCommonSql					'SELECT～今回請求額合計
								xSql = xSql & "," & xDenpyoKeyList(2, xIdx2)			'店舗CD
								xSql = xSql & ",'" & xDenpyoKeyList(6, xIdx2) & "'"		'店舗名称
								xSql = xSql & "," & xDenpyoKeyList(3, xIdx2)			'仕入先CD
								xSql = xSql & ",'" & xDenpyoKeyList(7, xIdx2) & "'"		'仕入先名称
								xSql = xSql & "," & xDenpyoKeyList(1, xIdx2)			'企業伝票番号
								xSql = xSql & ",'" & xDenpyoKeyList(4, xIdx2) & "'"		'精算仕入日
								If xDenpyoKeyList(5, xIdx2) = 1 Then
									xSql = xSql & ",行番号,'',-1 * 仕入数量,'',店舗仕入単価,-1 * 店舗仕入金額"
								Else
									xSql = xSql & ",行番号,'',仕入数量,'',店舗仕入単価,店舗仕入金額"
								End If
								xSql = xSql & ",0"						'金額
								xSql = xSql & ",0"						'消費税
								xSql = xSql & ",0"						'伝票枚数
								xSql = xSql & ",行番号+" & (xGyosuu-1)	'表示順
								xSql = xSql & ",0"						'レコード種別（0:明細行）
								xSql = xSql & "," & MAX_GYOSUU			'改頁KEY
								xSql = xSql & "," & xDenpyoKeyList(0, xIdx2)	'仕入伝票企業CD
								xSql = xSql & ",企業食材CD"					'企業食材CD
								xSql = xSql & ",業者食材CD"					'業者食材CD
								xSql = xSql & " FROM "
								xSql = xSql & "(SELECT 企業CD,行番号,仕入数量,企業食材CD,業者食材CD,店舗仕入単価,店舗仕入金額"
								xSql = xSql & " FROM S_仕入伝票MF"
								xSql = xSql & " WHERE S_仕入伝票MF.企業CD=" & xDenpyoKeyList(0, xIdx2)
								xSql = xSql & " AND S_仕入伝票MF.企業伝票番号=" & xDenpyoKeyList(1, xIdx2)
								xSql = xSql & ") AS S_仕入伝票MF"
								xSql = xSql & " UNION"
								xSql = xSql & " " & xDenpyoCommonSql					'SELECT～今回請求額合計
								xSql = xSql & "," & xDenpyoKeyList(2, xIdx2)			'店舗CD
								xSql = xSql & ",'" & xDenpyoKeyList(6, xIdx2) & "'"		'店舗名称
								xSql = xSql & "," & xDenpyoKeyList(3, xIdx2)			'仕入先CD
								xSql = xSql & ",'" & xDenpyoKeyList(7, xIdx2) & "'"		'仕入先名称
								xSql = xSql & "," & xDenpyoKeyList(1, xIdx2)			'企業伝票番号
								xSql = xSql & ",'" & xDenpyoKeyList(4, xIdx2) & "'"		'精算仕入日
								xSql = xSql & ",99999"		'行番号
								xSql = xSql & ",'【伝票計】'"
								xSql = xSql & ",-1"
								xSql = xSql & ",''"
								xSql = xSql & "," & xDenpyoKeyList(9, xIdx2)	'単価（消費税）
								xSql = xSql & "," & xDenpyoKeyList(8, xIdx2)	'明細金額
								xSql = xSql & ",0"		'金額
								xSql = xSql & ",0"		'消費税
								xSql = xSql & ",0"						'伝票枚数
								xSql = xSql & "," & (xGyosuu+10)			'表示順？？？？？？？？？？？
								xSql = xSql & ",1"						'レコード種別（1:合計行）
								xSql = xSql & "," & MAX_GYOSUU			'改頁KEY
								xSql = xSql & ",0"
								xSql = xSql & ",''"
								xSql = xSql & ",''"
								xSql = xSql & " FROM "
								
								' ここ見直し!!!!!！！！！！！！！！！！！！！！！！UNIONはダメ
								' ループの特性上、企業は固定。
								'あとは、店舗＝指定店舗or対象店舗群
								'仕入先CD＝指定仕入先or指定無し
								'日付＝指定日付orBETWEEN FROM TO
								'ORDERでがんばる
								'表示順が役に立たなくなるので、
								'ActiveReport側で改頁タイミング制御する
								'伝票単位改頁がないことを幸い。
								'請求側も丁寧に考慮
								'ループが「明細グループ挿入」⇒「合計行挿入」⇒「改頁空白行」⇒「明細」となるように
								xSql = xSql & "(SELECT 企業CD,企業伝票番号"
								xSql = xSql & " FROM S_仕入伝票HF"
								xSql = xSql & " WHERE S_仕入伝票HF.企業CD=" & xDenpyoKeyList(0, xIdx2)
								xSql = xSql & " AND S_仕入伝票HF.企業伝票番号=" & xDenpyoKeyList(1, xIdx2)
								xSql = xSql & ") AS S_仕入伝票HF"
								
							Next
'DEBUG用
'Response.Write vbCRLF & "仕入明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
							On Error Resume Next
							objConn.EXECUTE xSql,xRecCont
							If err<>0 Then
								asHTMLComment(xSql)
								Call asDisplayMsg(1035)
								Exit Function
							End If
							On Error Goto 0
							xGyosuu = xGyosuu + xRecCont
							
							Erase xDenpyoKeyList
							xDenpyoKeyIdx = 0
						End If
					Else
						ReDim Preserve xDenpyoKeyList(10, xDenpyoKeyIdx)
						xDenpyoKeyList(0, xDenpyoKeyIdx) = xMeisaiKeyData(1, xIdx)			'企業CD
						xDenpyoKeyList(1, xDenpyoKeyIdx) = CLng(xMeisaiKeyData(2, xIdx))	'企業伝票番号
						xDenpyoKeyList(2, xDenpyoKeyIdx) = CLng(xMeisaiKeyData(4, xIdx))	'店舗CD
						xDenpyoKeyList(3, xDenpyoKeyIdx) = CLng(xMeisaiKeyData(5, xIdx))	'仕入先CD
						xDenpyoKeyList(4, xDenpyoKeyIdx) = xMeisaiKeyData(6, xIdx)			'精算仕入日
						xDenpyoKeyList(5, xDenpyoKeyIdx) = CInt(xMeisaiKeyData(7, xIdx))	'伝票区分
						xDenpyoKeyList(6, xDenpyoKeyIdx) = xMeisaiKeyData(8, xIdx)			'店舗名称
						xDenpyoKeyList(7, xDenpyoKeyIdx) = xMeisaiKeyData(9, xIdx)			'仕入先名称
						xDenpyoKeyList(8, xDenpyoKeyIdx) = xMeisaiKeyData(10, xIdx)			'店舗伝票外税対象金額
						xDenpyoKeyList(9, xDenpyoKeyIdx) = xMeisaiKeyData(11, xIdx)			'店舗伝票外税消費税金額
						xDenpyoKeyList(10, xDenpyoKeyIdx) = xMeisaiKeyData(12, xIdx)		'店舗伝票合計金額
						xDenpyoKeyIdx = xDenpyoKeyIdx + 1
					End If
				End If
				
				If CInt(xMeisaiKeyData(0, xIdx)) = 1 Then
					'仕入データ
					'xMeisaiKeyData(1, xIdx)	'企業CD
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
							xHeaderline = xHeaderline + 1	'店舗ヘッダの行数加算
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
								xHeaderline = xHeaderline + 1	'仕入先ヘッダの行数加算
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
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
								Call asDisplayMsg(1030)
								Exit Function
							End If
						Else
							'日付請求計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
								Call asDisplayMsg(1030)
								Exit Function
							End If
							'日付計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
								Call asDisplayMsg(1030)
								Exit Function
							End If
						End If
					End If
					If xFlgUpdateShiireCd Then
						'仕入先計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
							Call asDisplayMsg(1031)
							Exit Function
						End If
					End If
					If xFlgUpdateTenpoCd Then
						If xBakMeisaiType = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1032)
								Exit Function
							End If
						ElseIf agintGokeiShiire = 0 AND agintGokeiHiduke = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1032)
								Exit Function
							End If
						End If
						'店舗請求合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
							Call asDisplayMsg(1032)
							Exit Function
						End If
						'店舗計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
							Call asDisplayMsg(1032)
							Exit Function
						End If
					End If
					'改頁
					If xFlgNewPage Then
						If Not(afInsertBlankData(xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
							Call asDisplayMsg(1033)
							Exit Function
						End If
					End If
					
					'行位置確認
					If xHeaderline > 0 Then
						xIntCheck = (xGyosuu + xHeaderline) Mod MAX_GYOSUU
						If xIntCheck >= 1 AND xIntCheck <= xHeaderline Then
							Call afInsertBlankData(xBakTenpoCd,xBakShiireCd,xGyosuu)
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
					
					Select Case agintDenpyoTani
					Case 0	'伝票出力単位：明細
	'					xSql = "INSERT INTO SVO_FC請求書発行"
	'					xSql = xSql & " SELECT '" & CStr(Session.SessionID) & "','" & agstrSystemDate & "'," & apSeikyuNo
	'					xSql = xSql & ",'" & agZerData(ZER_YUUBIN,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_SHOZAI1,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_SHOZAI2,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_TEL,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_FAX,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_MEISHOU,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_GINKOU,0) & "'"
	'					xSql = xSql & ",'" & agZerData(ZER_SITEN,0) & "'"
	'					if agZerData(ZER_SYUBETU,0) = "0" then
	'						xSql = xSql & ",'（普通）" & agZerData(ZER_KOUZA,0) & "'"
	'					elseif agZerData(ZER_SYUBETU,0) = "1" then
	'						xSql = xSql & ",'（当座）" & agZerData(ZER_KOUZA,0) & "'"
	'					else
	'						xSql = xSql & ",'" & agZerData(ZER_KOUZA,0) & "'"
	'					end if
	'					xSql = xSql & ",'" & agZeeData(ZEE_YUUBIN,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agZeeData(ZEE_SHOZAI1,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agZeeData(ZEE_SHOZAI2,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agZeeData(ZEE_TEL,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agZeeData(ZEE_FAX,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agZeeData(ZEE_MEISHOU,xZeeIdx) & "'"
	'					xSql = xSql & ",'" & agKingakuData(KINGAKU_SIMEBIRPT,xKingakuIdx) & "'"
	'					xSql = xSql & "," & agKingakuData(KINGAKU_ZEECD,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_ZENKAI,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_NYUKIN,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_CHOSEI,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_SABIKI,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_KONKAI,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_KONZEI,xKingakuIdx)
	'					xSql = xSql & "," & agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx)
	'					xSql = xSql & "," & xTenpoCd			'店舗CD
	'					xSql = xSql & ",'" & xTenpoNm & "'"		'店舗名称
	'					xSql = xSql & "," & xShiireCd			'仕入先CD
	'					xSql = xSql & ",'" & xShiireNm & "'"	'仕入先名称
	'					xSql = xSql & "," & xDenpyoNo			'企業伝票番号
	'					xSql = xSql & ",'" & xBakHiduke & "'"	'精算仕入日
	'					If xKubun = 1 Then
	'						xSql = xSql & ",行番号,'',-1 * 仕入数量,'',店舗仕入単価,-1 * 店舗仕入金額"
	'					Else
	'						xSql = xSql & ",行番号,'',仕入数量,'',店舗仕入単価,店舗仕入金額"
	'					End If
	'					xSql = xSql & ",0"						'金額
	'					xSql = xSql & ",0"						'消費税
	'					xSql = xSql & ",0"						'伝票枚数
	'					xSql = xSql & ",行番号+" & (xGyosuu-1)	'表示順
	'					xSql = xSql & ",0"						'レコード種別（0:明細行）
	'					xSql = xSql & "," & MAX_GYOSUU			'改頁KEY
	'					xSql = xSql & "," & xMeisaiKeyData(1, xIdx)	'仕入伝票企業CD
	'					xSql = xSql & ",企業食材CD"					'企業食材CD
	'					xSql = xSql & ",業者食材CD"					'業者食材CD
	'					xSql = xSql & " FROM "
	'					xSql = xSql & "(SELECT 企業CD,行番号,仕入数量,企業食材CD,業者食材CD,店舗仕入単価,店舗仕入金額"
	'					xSql = xSql & " FROM S_仕入伝票MF"
	'					xSql = xSql & " WHERE S_仕入伝票MF.企業CD=" & xMeisaiKeyData(1, xIdx)
	'					xSql = xSql & " AND S_仕入伝票MF.企業伝票番号=" & xMeisaiKeyData(2, xIdx)
	'					xSql = xSql & ") AS S_仕入伝票MF"
'DEBUG用
'Response.Write vbCRLF & "仕入明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
	'					On Error Resume Next
	'					objConn.EXECUTE xSql,xRecCont
	'					If err<>0 Then
	'						asHTMLComment(xSql)
	'						Call asDisplayMsg(1035)
	'						Exit Function
	'					End If
	'					On Error Goto 0
	'					xGyosuu = xGyosuu + xRecCont
	'					If agintGokeiDenpyo = 1 Then
	'						'伝票計挿入
	'						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'店舗伝票外税対象金額
	'						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'店舗伝票外税消費税金額
	'						xZeikomi = CLng(xMeisaiKeyData(12, xIdx))	'店舗伝票合計金額
	'						Call asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)
	'						xKoumoku = "【伝票計】"
	'						If Not(afInsertGokeiData(xTenpoCd,xTenpoNm,xShiireCd,xShiireNm, _
	'								xGyosuu,xKoumoku,KEY_DENPYO)) Then
	'							Call asDisplayMsg(1037)
	'							Exit Function
	'						End If
	'					End If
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
						xSql = xSql & "," & xKingaku		'店舗伝票外税対象金額
						xSql = xSql & "," & xZeikomi		'店舗伝票合計金額
						xSql = xSql & "," & xShohizei		'店舗伝票外税消費税金額
						xSql = xSql & ",0"					'伝票枚数
						xSql = xSql & "," & xGyosuu			'表示順
						xSql = xSql & ",0"					'レコード種別（0:明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & ",0"
						xSql = xSql & ",''"
						xSql = xSql & ",''"
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "仕入伝票データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							Call asDisplayMsg(1039)
							Exit Function
						End If
						On Error Goto 0
						xGyosuu = xGyosuu + 1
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
				Else
					'請求データ
					'xMeisaiKeyData(1, xIdx)	'企業CD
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
							Else
								xHeaderline = xHeaderline + 1	'店舗ヘッダの行数加算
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
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
								Call asDisplayMsg(1050)
								Exit Function
							End If
						End If
					End If
					If xFlgUpdateHiduke Then
						If xBakMeisaiType <> 1 Then
							'日付請求計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
								Call asDisplayMsg(1050)
								Exit Function
							End If
						End If
						'日付計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
							Call asDisplayMsg(1050)
							Exit Function
						End If
					End If
					If xFlgUpdateShiireCd Then
						'仕入先計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
							Call asDisplayMsg(1051)
							Exit Function
						End If
					End If
					If xFlgUpdateTenpoCd Then
						If xBakMeisaiType = 1 Then
							'店舗仕入合計挿入
							If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
									xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
								Call asDisplayMsg(1052)
								Exit Function
							End If
						End If
						'店舗請求合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
							Call asDisplayMsg(1052)
							Exit Function
						End If
						'店舗計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
							Call asDisplayMsg(1052)
							Exit Function
						End If
					Else
						If xBakMeisaiType = 1 AND agintGokeiTenpo = 1 Then
							If agintGokeiShiire = 1 or agintGokeiHiduke = 0 Then
								'店舗仕入合計挿入
								If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
										xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
									Call asDisplayMsg(1052)
									Exit Function
								End If
							End If
						End If
					End If
					If xFlgNewPage Then
						'改頁
						If Not(afInsertBlankData(xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
							Call asDisplayMsg(1053)
							Exit Function
						End If
					ElseIf xFlgNewLine Then
						Call afInsertBlankLine(xBakTenpoCd,xBakShiireCd,xGyosuu)
					End If
					
					'行位置確認
					If xHeaderline > 0 Then
						xIntCheck = (xGyosuu + xHeaderline) Mod MAX_GYOSUU
						If xIntCheck >= 1 AND xIntCheck <= xHeaderline Then
							Call afInsertBlankData(xBakTenpoCd,xBakShiireCd,xGyosuu)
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
					
					Select Case agintDenpyoTani
					Case 0,1	'伝票出力単位：明細,伝票
						xKoumoku = xMeisaiKeyData(13, xIdx)			'請求項目
						xKingaku = CLng(xMeisaiKeyData(10, xIdx))	'請求金額
						xShohizei = CLng(xMeisaiKeyData(11, xIdx))	'消費税
						'金額、消費税積み上げ
						Call asGetSeikyuShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei)
						If xKubun = 1 Then	'値引
							xShohizei = 0
							xZeikomi = 0
						Else
							If apShohizei(KEY_DENPYO) = 0 Then
								xShohizei = 0
								xZeikomi = 0
							Else
								xZeikomi = xKingaku + xShohizei
							End If
						End If
						xSql = apCommonSql
						xSql = xSql & "," & xTenpoCd		'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"	'店舗名称
						xSql = xSql & ",0"					'仕入先CD
						xSql = xSql & ",''"					'仕入先名称
						xSql = xSql & ",-1"					'伝票番号
						If Right(xHiduke, 2) = "99" Then
							xSql = xSql & ",''"						'日付
						Else
							xSql = xSql & ",'" & xHiduke & "'"		'日付
						End If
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
						xSql = xSql & ",3"					'レコード種別（3:請求明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & ",0"
						xSql = xSql & ",''"
						xSql = xSql & ",''"
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "請求明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							call asDisplayMsg(1055)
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
						If xKubun = 1 Then
							'値引
							xShohizei = 0
							xZeikomi = 0
						Else
							If apShohizei(KEY_DENPYO) = 0 Then
								xShohizei = 0
								xZeikomi = 0
							Else
								xZeikomi = xKingaku + xShohizei
							End If
						End If
						xSql = apCommonSql
						xSql = xSql & "," & xTenpoCd		'店舗CD
						xSql = xSql & ",'" & xTenpoNm & "'"	'店舗名称
						xSql = xSql & ",0"					'仕入先CD
						xSql = xSql & ",''"					'仕入先名称
						xSql = xSql & ",-1"					'伝票番号
						If Right(xHiduke, 2) = "99" Then
							xSql = xSql & ",''"			'日付
						Else
							xSql = xSql & ",'" & xHiduke & "'"	'日付
						End If
						xSql = xSql & ",0"					'行番号
						xSql = xSql & ",'" & xKoumoku & "'"	'請求項目
						xSql = xSql & ",-1"					'仕入数量
						xSql = xSql & ",''"					'単価単位名称
						xSql = xSql & "," & xShohizei		'消費税
						xSql = xSql & "," & xKingaku		'請求金額
						xSql = xSql & "," & xZeikomi		'金額
						xSql = xSql & "," & xShohizei		'消費税
						xSql = xSql & ",0"					'伝票枚数
						xSql = xSql & "," & xGyosuu			'表示順
						xSql = xSql & ",8"					'レコード種別（8:合計のみ：請求明細行）
						xSql = xSql & "," & MAX_GYOSUU		'改頁KEY
						xSql = xSql & ",0"
						xSql = xSql & ",''"
						xSql = xSql & ",''"
						xSql = xSql & ")"
'DEBUG用
'Response.Write vbCRLF & "請求明細データ挿入<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
						On Error Resume Next
						objConn.EXECUTE xSql,xRecCont
						If err<>0 Then
							asHTMLComment(xSql)
							call asDisplayMsg(1057)
							exit function
						End If
						On Error Goto 0
						xGyosuu = xGyosuu + 1
					End Select
				End If
				'バックアップ
				xBakMeisaiType = CInt(xMeisaiKeyData(0, xIdx))
			Next
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(3)
			'☆☆☆　Satus表示　☆☆☆☆
			
			'明細表示の場合に、項目と単価単位をデータ格納
			If agintDenpyoTani=0 Then
				xSql = "UPDATE SVO_FC請求書発行 SET 項目=(SELECT 企業食材名称 FROM M_企業食材"
				xSql = xSql & " WHERE M_企業食材.企業CD=SVO_FC請求書発行.企業CD"
				xSql = xSql & " AND M_企業食材.企業食材CD=SVO_FC請求書発行.企業食材CD"
				xSql = xSql & ")"
				xSql = xSql & ",単価単位=(SELECT 単位名称 FROM M_単位"
				xSql = xSql & " WHERE M_単位.単位CD=(SELECT 単価単位 FROM M_業者企業食材"
				xSql = xSql & " WHERE M_業者企業食材.企業CD=SVO_FC請求書発行.企業CD"
				xSql = xSql & " AND M_業者企業食材.業者食材CD=SVO_FC請求書発行.業者食材CD"
				xSql = xSql & " AND M_業者企業食材.業者CD=SVO_FC請求書発行.仕入先CD)"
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
					exit function
				End If
				On Error Goto 0
			End If
			'合計に合わせて更新
			If agintGokeiTenpo = 0 Then
				If agintGokeiShiire = 0 Then
					xSql = "UPDATE SVO_FC請求書発行 SET 店舗CD=0,仕入先CD=0"
				Else
					xSql = "UPDATE SVO_FC請求書発行 SET 店舗CD=0"
				End If
			Else
				If agintGokeiShiire = 0 Then
					xSql = "UPDATE SVO_FC請求書発行 SET 仕入先CD=0"
				Else
					xSql = ""
				End If
			End If
			If xSql <> "" Then
				xSql = xSql & " WHERE SESSIONID='" & CStr(Session.SessionID) & "'"
				xSql = xSql & " AND 作成日時='" & agstrSystemDate & "'"
				xSql = xSql & " AND 請求書番号=" & apSeikyuNo
'DEBUG用
'Response.Write vbCRLF & "項目更新<textarea name=""xSql"" cols=""120"" rows=""5"">" & xSql & "</textarea>"
'Response.End
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					call asDisplayMsg(1059)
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
					If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_HIDUKE)) then
						Call asDisplayMsg(1060)
						Exit Function
					End If
				Else
					'日付請求計挿入
					If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_HIDUKE)) then
						Call asDisplayMsg(1060)
						Exit Function
					End If
				End If
				' 日付計挿入
				If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
						xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_HIDUKE)) then
					Call asDisplayMsg(1060)
					Exit Function
				End If
			End If
			If agintGokeiShiire = 1 Then
				If xBakShiireCd <> 0 Then
					'仕入先計挿入
					If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_SHIIRE)) then
						Call asDisplayMsg(1061)
						Exit Function
					End If
				End If
			End If
			If agintGokeiTenpo = 1 Then
				If xBakMeisaiType = 1 Then
					'店舗仕入合計挿入
					If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
						Call asDisplayMsg(1062)
						Exit Function
					End If
				Else
					If agintGokeiShiire = 0 AND agintGokeiHiduke = 1 Then
						'店舗仕入合計挿入
						If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
								xBakTenpoNm,xBakShiireNm,xGyosuu,IRE_TENPO)) then
							Call asDisplayMsg(1062)
							Exit Function
						End If
					End If
					'店舗請求合計挿入
					If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
							xBakTenpoNm,xBakShiireNm,xGyosuu,SEI_TENPO)) then
						Call asDisplayMsg(1062)
						Exit Function
					End If
				End If
				'店舗計挿入
				If Not(afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke, _
						xBakTenpoNm,xBakShiireNm,xGyosuu,KEY_TENPO)) then
					Call asDisplayMsg(1062)
					Exit Function
				End If
			End If
			'☆☆☆　Satus表示　☆☆☆☆
				call csSetPGSTATUS_Bar(1)
			'☆☆☆　Satus表示　☆☆☆☆
		End Select
		xSql = "SELECT 行番号,請求項目,請求金額,消費税 FROM O_FC請求書明細"
		xSql = xSql & " "
		xSql = xSql & "WHERE 企業CD=" & apFCZerCd
		xSql = xSql & " AND 請求書番号=" & apSeikyuNo
		xSql = xSql & " AND 合計区分=0 AND 請求区分=0"
		Select Case cfMkArraySearchData(xSql,xRecCont,xMeisaiData,False)
		Case SQL_NG
		'エラー時の処理
			asHTMLComment(xSql)
			Call asDisplayMsg(1063)
			Exit Function
		Case SQL_DATA_NONE
		'データ無し処理
			'asHTMLComment(xSql)
			'Call asDisplayMsg(2063)
			'Exit Function
		Case SQL_SUCCESS
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入値引データの挿入
			If xGyosuu Mod MAX_GYOSUU <> 1 Then
				Call afInsertBlankLine(xBakTenpoCd,xBakShiireCd,xGyosuu)
			End If
			For xMeisaiIdx = 0 To UBound(xMeisaiData,2)
				xGyoNo = xMeisaiData(0, xMeisaiIdx)				'行番号
				xKoumoku = xMeisaiData(1, xMeisaiIdx)			'請求項目
				xKingaku = CLng(xMeisaiData(2, xMeisaiIdx))		'請求金額
				xShohizei = CLng(xMeisaiData(3, xMeisaiIdx))	'消費税
				xZeikomi = xKingaku + xShohizei
				xShohizei = 0
				xZeikomi = 0
				xSql = apCommonSql
				xSql = xSql & ",0"					'店舗CD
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
				xSql = xSql & ",0"
				xSql = xSql & ",''"
				xSql = xSql & ",''"
				xSql = xSql & ")"
				On Error Resume Next
				objConn.EXECUTE xSql,xRecCont
				If err<>0 Then
					asHTMLComment(xSql)
					call asDisplayMsg(1064)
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
	If apintPageSaisyukei = 1 Then
		'最終計改頁
		If Not(afInsertBlankData(xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
			Call asDisplayMsg(1070)
			exit function
		end If
	else
		If Not(afInsertBlankLine(xBakTenpoCd,xBakShiireCd,xGyosuu)) Then
			Call asDisplayMsg(1071)
			exit function
		end If
	end If
	
	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【仕入額合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)
				apKingaku(KEY_KIGYO) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				apShohizei(KEY_KIGYO) = 0
				apZeikomi(KEY_KIGYO) = 0
				If Not(afInsertGokeiData(0,"",0,"",xGyosuu,xKoumoku,KEY_KIGYO)) Then
					Call asDisplayMsg(1072)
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
				apKingaku(KEY_SEIKYU) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				apShohizei(KEY_SEIKYU) = 0
				apZeikomi(KEY_SEIKYU) = 0
				If Not(afInsertGokeiData(0,"",0,"",xGyosuu,xKoumoku,KEY_SEIKYU)) Then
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
				apKingaku(KEY_NEBIKI) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				apShohizei(KEY_NEBIKI) = 0
				apZeikomi(KEY_NEBIKI) = 0
				If Not(afInsertGokeiData(0,"",0,"",xGyosuu,xKoumoku,KEY_NEBIKI)) Then
					Call asDisplayMsg(1074)
					Exit Function
				End If
				Exit For
			End If
		End If
	Next
	
	For xIdx = 0 to UBound(agSeikyuGokeiData,2)
		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "【御請求合計】" Then
				xKoumoku = agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx)
				apKingaku(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
				apShohizei(KEY_TOTAL) = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
				apZeikomi(KEY_TOTAL) = apKingaku(KEY_TOTAL) + apShohizei(KEY_TOTAL)
				If Not(afInsertGokeiData(0,"",0,"",xGyosuu,xKoumoku,KEY_TOTAL)) Then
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
	
	' 最終行まで空行挿入
	If Not(afInsertBlankData(0,0,xGyosuu)) Then
		Call asDisplayMsg(1079)
		Exit Function
	End If
	
	afCreateWkSeikyuNo = True
	
End Function


Sub asGetCommonInsertSql(xSeikyuNo,xZeeIdx,xKingakuIdx)
'************************************************************************
'*  関数名      : Sub asGetCommonInsertSql()
'*  版数        : 001
'*  機能概要    : 共通SQL取得
'************************************************************************
	apCommonSql = "INSERT INTO SVO_FC請求書発行 VALUES"
	apCommonSql = apCommonSql & "('" & CStr(Session.SessionID) & "'"
	apCommonSql = apCommonSql & ",'" & agstrSystemDate & "'"
	apCommonSql = apCommonSql & ",'" & xSeikyuNo & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_YUUBIN,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SHOZAI1,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SHOZAI2,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_TEL,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_FAX,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_MEISHOU,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_GINKOU,0) & "'"
	apCommonSql = apCommonSql & ",'" & agZerData(ZER_SITEN,0) & "'"
	if agZerData(ZER_SYUBETU,0) = "0" then
		apCommonSql = apCommonSql & ",'（普通）" & agZerData(ZER_KOUZA,0) & "'"
	elseif agZerData(ZER_SYUBETU,0) = "1" then
		apCommonSql = apCommonSql & ",'（当座）" & agZerData(ZER_KOUZA,0) & "'"
	else
		apCommonSql = apCommonSql & ",'" & agZerData(ZER_KOUZA,0) & "'"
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
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_CHOSEI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_SABIKI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_KONKAI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_KONZEI,xKingakuIdx)
	apCommonSql = apCommonSql & "," & agKingakuData(KINGAKU_SEIKYUKEI,xKingakuIdx)
End Sub


Function afGetNyukinInsertSql(xHiduke,xKingaku,xGyosuu)
'************************************************************************
'*  関数名      : Function afGetNyukinInsertSql()
'*  版数        : 001
'*  機能概要    : 入金用SQL取得
'************************************************************************
Dim xSql
	
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行 VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & ",0,'',0,''"	'店舗CD,店舗名称,仕入先CD,仕入先
	xSql = xSql & ",-1"			'伝票番号
	if Right(xHiduke, 2) = "99" then
		xSql = xSql & ",''"
	else
		xSql = xSql & ",'" & xHiduke & "'"
	end if
	xSql = xSql & ",0"			'行番号
	xSql = xSql & ",'入金'"		'項目
	xSql = xSql & ",-1,'',0"	'数量,単価単位,単価
	xSql = xSql & "," & xKingaku
	xSql = xSql & ",0,0"		'税込金額,消費税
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
	xSql = xSql & ")"
	
	afGetNyukinInsertSql = xSql
	
End Function


Function afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,xBakTenpoNm,xBakShiireNm,ByRef xGyosuu,xKey)
'************************************************************************
'*  関数名      : function afInsertGokei()
'*  機能概要    : 請求書レポート発行用ワークに合計行を挿入する（日付計、仕入先計、店舗計専用）
'*  戻り値      : True:成功、False:エラー発生
'************************************************************************
Dim xKoumoku
Dim xTempFlg
	'asHTMLComment("afInsertGokei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,xBakTenpoNm,xBakShiireNm,xGyosuu," & xKey & ")")
	afInsertGokei = True
	Select Case xKey
	Case IRE_HIDUKE
		'日付仕入計挿入
		Call asGetShiireShohizei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,IRE_HIDUKE)
		apKingaku(KEY_HIDUKE) = apKingaku(IRE_HIDUKE)
		apShohizei(KEY_HIDUKE) = apShohizei(IRE_HIDUKE)
		If apKingaku(IRE_HIDUKE) <> 0 Then
			If Right(xBakHiduke, 2) = "99" Then
				xKoumoku = "《" & Left(xBakHiduke, 7) & "　仕入計》"
			Else
				xKoumoku = "《" & xBakHiduke & "　仕入計》"
			End If
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_HIDUKE)) Then
				afInsertGokei = False
			End If
		End If
	Case SEI_HIDUKE
		'日付請求計挿入
		Call asGetSeikyuShohizei(xZeeIdx,xBakTenpoCd,xBakHiduke,SEI_HIDUKE)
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
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,SEI_HIDUKE)) Then
				afInsertGokei = False
			End If
		End If
	Case KEY_HIDUKE
		'日付計挿入
		If apKingaku(KEY_HIDUKE) <> 0 Then
			If apShohizei(KEY_HIDUKE) <> 0 Then
				apZeikomi(KEY_HIDUKE) = apKingaku(KEY_HIDUKE) + apShohizei(KEY_HIDUKE)
			Else
				apZeikomi(KEY_HIDUKE) = 0
			End If
			If Right(xBakHiduke, 2) = "99" Then
				xKoumoku = "【" & Left(xBakHiduke, 7) & "　計】"
			Else
				xKoumoku = "【" & xBakHiduke & "　計】"
			End If
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,KEY_HIDUKE)) Then
				afInsertGokei = False
			End If
		End If
	Case KEY_SHIIRE
		'仕入先計挿入
		Call asGetShiireShohizei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,KEY_SHIIRE)
		If IsNull(xBakShiireNm) Then
			xKoumoku = "【仕入合計】"
		Else
			xKoumoku = "【" & xBakShiireNm & "　仕入合計】"
		End If
		If apKingaku(KEY_SHIIRE) <> 0 Then
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,KEY_SHIIRE)) Then
				afInsertGokei = False
			End If
		End If
	Case IRE_TENPO
		'店舗仕入合計挿入
		Call asGetShiireShohizei(xZeeIdx,xBakTenpoCd,xBakShiireCd,xBakHiduke,IRE_TENPO)
		apKingaku(KEY_TENPO) = apKingaku(IRE_TENPO)
		apShohizei(KEY_TENPO) = apShohizei(IRE_TENPO)
		If apKingaku(IRE_TENPO) <> 0 Then
			If IsNull(xBakTenpoNm) Then
				xKoumoku = "《仕入合計》"
			Else
				xKoumoku = "《" & xBakTenpoNm & "　仕入合計》"
			End If
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,IRE_TENPO)) Then
				afInsertGokei = False
			End If
		End If
	Case SEI_TENPO
		'店舗請求合計挿入
		Call asGetSeikyuShohizei(xZeeIdx,xBakTenpoCd,xBakHiduke,SEI_TENPO)
		If apKingaku(KEY_TENPO) <> 0 Then
			apKingaku(KEY_TENPO) = apKingaku(KEY_TENPO) + apKingaku(SEI_TENPO)
			If apShohizei(KEY_TENPO) <> 0 AND apShohizei(SEI_TENPO) <> 0 Then
				apShohizei(KEY_TENPO) = apShohizei(KEY_TENPO) + apShohizei(SEI_TENPO)
			Else
				apShohizei(KEY_TENPO) = 0
			End If
		End If
		If apKingaku(SEI_TENPO) <> 0 Then
			If IsNull(xBakTenpoNm) Then
				xKoumoku = "《請求合計》"
			Else
				xKoumoku = "《" & xBakTenpoNm & "　請求合計》"
			End If
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,SEI_TENPO)) Then
				afInsertGokei = False
			End If
		End If
	Case KEY_TENPO
		'店舗計挿入
		If apKingaku(KEY_TENPO) <> 0 Then
			If apShohizei(KEY_TENPO) <> 0 Then
				apZeikomi(KEY_TENPO) = apKingaku(KEY_TENPO) + apShohizei(KEY_TENPO)
			Else
				apZeikomi(KEY_TENPO) = 0
			End If
			If IsNull(xBakTenpoNm) Then
				xKoumoku = "【合計】"
			Else
				xKoumoku = "【" & xBakTenpoNm & "　合計】"
			End If
			If Not(afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,xGyosuu,xKoumoku,KEY_TENPO)) Then
				afInsertGokei = False
			End If
		End If
	End Select
End Function


function afInsertGokeiData(xBakTenpoCd,xBakTenpoNm,xBakShiireCd,xBakShiireNm,ByRef xGyosuu,xKoumoku,xKey)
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xDenpyoNum		'伝票枚数
Dim xKingaku		'消費税対象金額計
Dim xShohizei		'消費税額
Dim xZeikomi		'合計金額
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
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
	
	' SQL文
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行 VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & "," & xBakTenpoCd & ",'" & xBakTenpoNm & "'"
	xSql = xSql & "," & xBakShiireCd & ",'" & xBakShiireNm & "'"
	xSql = xSql & ",-1"		'伝票番号
	xSql = xSql & ",''"		'日付
	xSql = xSql & ",-1"		'行番号
	xSql = xSql & ",'" & xKoumoku & "'"
	xSql = xSql & ",-1,''"
	xSql = xSql & "," & xShohizei	'単価（消費税）
	xSql = xSql & "," & xKingaku	'明細金額
	xSql = xSql & "," & xZeikomi	'金額
	xSql = xSql & "," & xShohizei	'消費税
	xSql = xSql & "," & xDenpyoNum	'伝票枚数
	xSql = xSql & "," & xGyosuu		'表示順
	if agintDenpyoTani = 2 then
		xSql = xSql & ",6"			'レコード種別（6:合計のみ：合計行）
	else
		xSql = xSql & ",1"			'レコード種別（1:合計行）
	end if
	xSql = xSql & "," & MAX_GYOSUU
	xSql = xSql & ",0"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	xSql = xSql & ")"
	
'DEBUG用
'Response.Write vbCRLF & "合計行<textarea name=""xSql"" cols=""120"" rows=""4"">" & xSql & "</textarea>"
'Response.End
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		exit function
	end if
	xGyosuu = xGyosuu + 1
	
	apKingaku(xKey) = 0
	apShohizei(xKey) = 0
	apZeikomi(xKey) = 0
	apDenpyoNum(xKey) = 0
	
	afInsertGokeiData = true
	
end function


function afInsertBlankData(xBakTenpoCd,xBakShiireCd,ByRef xGyosuu)
'************************************************************************
'*  関数名      : function afInsertBlankData()
'*  版数        : 001
'*  機能概要    : 最大行まで空行を挿入する
'*  引数        : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*              : ByRef xGyosuu : 呼び出し元から引き継いだパラメタ(IN/OUT)
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
	
	afInsertBlankData = false
	
	Do While xGyosuu Mod MAX_GYOSUU <> 1
		if Not(afInsertBlankLine(xBakTenpoCd,xBakShiireCd,xGyosuu)) then
			exit function
		end if
		'xGyosuu = xGyosuu + 1 はafInsertBlankLineで処理
	Loop
	
	afInsertBlankData = true
	
end function


function afInsertBlankLine(xBakTenpoCd,xBakShiireCd,ByRef xGyosuu)
'************************************************************************
'*  関数名      : function afInsertBlankLine()
'*  版数        : 001
'*  機能概要    : 空行を一行挿入する
'*  引数        : xBakTenpoCd : 呼び出し元から引き継いだパラメタ
'*              : xBakShiireCd : 呼び出し元から引き継いだパラメタ
'*              : ByRef xGyosuu : 呼び出し元から引き継いだパラメタ(IN/OUT)
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
'************************************************************************
Dim xSql			'SQL文
Dim xRecCont		'処理レコード数
	
	afInsertBlankLine = false
	
On Error Resume Next
	
	if xBakTenpoCd = 99999 then
		xBakTenpoCd = 0
	end if
	' SQL文
	xSql = apCommonSql	'INSERT INTO SVO_FC請求書発行 VALUES 後のSESSIONID～今回請求額合計
	xSql = xSql & "," & xBakTenpoCd & ",''," & xBakShiireCd & ",''"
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
	xSql = xSql & ",0"
	xSql = xSql & ",''"
	xSql = xSql & ",''"
	xSql = xSql & ")"
	
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		exit function
	end if
	xGyosuu = xGyosuu + 1
	
	afInsertBlankLine = true
	
end function


Sub asGetShiireShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei,xZeikomi)
'************************************************************************
'*  関数名      : Sub asGetShiireShohizeiDenpyo()
'*  機能概要    : 伝票金額、消費税の積み上げ
'************************************************************************
Dim xTempFlg
	If xKubun = 1 Then	'値引
		xTempFlg = -1
	Else
		xTempFlg = 1
	End If
	Select Case CInt(agZeeData(ZEE_SHIIREZEITANI,xZeeIdx))
	Case 0	'伝票
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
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
	Case 1	'仕入先/店舗/日
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
	Case 2	'店舗/日
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'仕入先計
		apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
		apShohizei(KEY_SHIIRE) = 0
		apZeikomi(KEY_SHIIRE) = 0
	Case 3	'仕入先/日
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'店舗計
		apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_TENPO) = 0
		apZeikomi(IRE_TENPO) = 0
	Case 4	'日
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'仕入先計
		apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
		apShohizei(KEY_SHIIRE) = 0
		apZeikomi(KEY_SHIIRE) = 0
		'店舗計
		apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_TENPO) = 0
		apZeikomi(IRE_TENPO) = 0
	Case 5	'仕入先/店舗/月
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
	Case 6	'店舗/月
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'仕入先計
		apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
		apShohizei(KEY_SHIIRE) = 0
		apZeikomi(KEY_SHIIRE) = 0
	Case 7	'仕入先/月
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'仕入先計
		apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
		apShohizei(KEY_SHIIRE) = 0
		apZeikomi(KEY_SHIIRE) = 0
		'店舗計
		apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_TENPO) = 0
		apZeikomi(IRE_TENPO) = 0
	Case 8	'月
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_HIDUKE) = 0
		apZeikomi(IRE_HIDUKE) = 0
		'仕入先計
		apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apKingaku(KEY_DENPYO)
		apShohizei(KEY_SHIIRE) = 0
		apZeikomi(KEY_SHIIRE) = 0
		'店舗計
		apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + apKingaku(KEY_DENPYO)
		apShohizei(IRE_TENPO) = 0
		apZeikomi(IRE_TENPO) = 0
	End Select
End Sub


Sub asGetShiireShohizei(xZeeIdx,xTenpoCd,xShiireCd,xHiduke,xKey)
'************************************************************************
'*  関数名      : Sub asGetShiireShohizei()
'*  機能概要    : 仕入消費税の取得
'************************************************************************
Dim xIdx	'一時INDEX
Dim apSeikyuNo	'請求書番号
	
	apSeikyuNo = CLng(agZeeData(ZEE_SEIKYUCD,xZeeIdx))
	Select Case CInt(agZeeData(ZEE_SHIIREZEITANI,xZeeIdx))
	Case 0	'伝票
	Case 1	'仕入先/店舗/日
		Select Case xKey
		Case IRE_HIDUKE
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 日付計で消費税の表示
			apKingaku(IRE_HIDUKE) = 0
			apShohizei(IRE_HIDUKE) = 0
			apZeikomi(IRE_HIDUKE) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd or agintGokeiTenpo = 0 Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd or agintGokeiShiire = 0 Then
							If agShiireZeiData(SHIIREZEI_HIDUKE,xIdx) = xHiduke Then
								'店舗/仕入先/日付が一致
								apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
								apShohizei(IRE_HIDUKE) = apShohizei(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
							End If
						End If
					End If
				End If
			Next
			If apShohizei(IRE_HIDUKE) <> 0 Then
				apZeikomi(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apShohizei(IRE_HIDUKE)
			End If
		Case KEY_SHIIRE
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入先計で消費税の表示
			apKingaku(KEY_SHIIRE) = 0
			apShohizei(KEY_SHIIRE) = 0
			apZeikomi(KEY_SHIIRE) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd or agintGokeiTenpo = 0 Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd Then
							'店舗/仕入先が一致
							apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
							apShohizei(KEY_SHIIRE) = apShohizei(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
						End If
					End If
				End If
			Next
			If apShohizei(KEY_SHIIRE) <> 0 Then
				apZeikomi(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apShohizei(KEY_SHIIRE)
			End If
		Case IRE_TENPO
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			apKingaku(IRE_TENPO) = 0
			apShohizei(IRE_TENPO) = 0
			apZeikomi(IRE_TENPO) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd Then
						'店舗が一致
						apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
						apShohizei(IRE_TENPO) = apShohizei(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
					End If
				End If
			Next
			If apShohizei(IRE_TENPO) <> 0 Then
				apZeikomi(IRE_TENPO) = apKingaku(IRE_TENPO) + apShohizei(IRE_TENPO)
			End If
		End Select
	Case 2	'店舗/日
		Select Case xKey
		Case IRE_HIDUKE
			if agintGokeiShiire = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入先計がOFFなら日付計で消費税の表示
				apKingaku(IRE_HIDUKE) = 0
				apShohizei(IRE_HIDUKE) = 0
				apZeikomi(IRE_HIDUKE) = 0
				For xIdx=0 To agShiireZeiCount - 1
					If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd or agintGokeiTenpo = 0 Then
							If agShiireZeiData(SHIIREZEI_HIDUKE,xIdx) = xHiduke Then
								'店舗/日付が一致
								apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
								apShohizei(IRE_HIDUKE) = apShohizei(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
							End If
						End If
					End If
				Next
				If apShohizei(IRE_HIDUKE) <> 0 Then
					apZeikomi(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apShohizei(IRE_HIDUKE)
				End If
			End If
		Case KEY_SHIIRE
		Case IRE_TENPO
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			apKingaku(IRE_TENPO) = 0
			apShohizei(IRE_TENPO) = 0
			apZeikomi(IRE_TENPO) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd Then
						'店舗が一致
						apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
						apShohizei(IRE_TENPO) = apShohizei(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
					End If
				End If
			Next
			If apShohizei(IRE_TENPO) <> 0 Then
				apZeikomi(IRE_TENPO) = apKingaku(IRE_TENPO) + apShohizei(IRE_TENPO)
			End If
		End Select
	Case 3	'仕入先/日
		Select Case xKey
		Case IRE_HIDUKE
			if agintGokeiTenpo = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計がOFFなら日付計で消費税の表示
				apKingaku(IRE_HIDUKE) = 0
				apShohizei(IRE_HIDUKE) = 0
				apZeikomi(IRE_HIDUKE) = 0
				For xIdx=0 To agShiireZeiCount - 1
					If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd or agintGokeiShiire = 0 Then
							If agShiireZeiData(SHIIREZEI_HIDUKE,xIdx) = xHiduke Then
								'仕入先/日付が一致
								apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
								apShohizei(IRE_HIDUKE) = apShohizei(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
							End If
						End If
					End If
				Next
				If apShohizei(IRE_HIDUKE) <> 0 Then
					apZeikomi(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apShohizei(IRE_HIDUKE)
				End If
			End If
		Case KEY_SHIIRE
			if agintGokeiTenpo = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計がOFFなら仕入先計で消費税の表示
				apKingaku(KEY_SHIIRE) = 0
				apShohizei(KEY_SHIIRE) = 0
				apZeikomi(KEY_SHIIRE) = 0
				For xIdx=0 To agShiireZeiCount - 1
					If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd Then
							'仕入先が一致
							apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
							apShohizei(KEY_SHIIRE) = apShohizei(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
						End If
					End If
				Next
				If apShohizei(KEY_SHIIRE) <> 0 Then
					apZeikomi(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apShohizei(KEY_SHIIRE)
				End If
			End If
		Case IRE_TENPO
		End Select
	Case 4	'日
		Select Case xKey
		Case IRE_HIDUKE
			if agintGokeiShiire = 0 and agintGokeiTenpo = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入先計と店舗計がともにOFFなら日付計で消費税の表示開始
				apKingaku(IRE_HIDUKE) = 0
				apShohizei(IRE_HIDUKE) = 0
				apZeikomi(IRE_HIDUKE) = 0
				For xIdx=0 To agShiireZeiCount - 1
					If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If agShiireZeiData(SHIIREZEI_HIDUKE,xIdx) = xHiduke Then
							'日付が一致
							apKingaku(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
							apShohizei(IRE_HIDUKE) = apShohizei(IRE_HIDUKE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
						End If
					End If
				Next
				If apShohizei(IRE_HIDUKE) <> 0 Then
					apZeikomi(IRE_HIDUKE) = apKingaku(IRE_HIDUKE) + apShohizei(IRE_HIDUKE)
				End If
			End If
		Case KEY_SHIIRE
		Case IRE_TENPO
		End Select
	Case 5	'仕入先/店舗/月
		Select Case xKey
		Case IRE_HIDUKE
		Case KEY_SHIIRE
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 仕入先計で消費税の表示
			apKingaku(KEY_SHIIRE) = 0
			apShohizei(KEY_SHIIRE) = 0
			apZeikomi(KEY_SHIIRE) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd or agintGokeiTenpo = 0 Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd Then
							'店舗/仕入先が一致
							apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
							apShohizei(KEY_SHIIRE) = apShohizei(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
						End If
					End If
				End If
			Next
			If apShohizei(KEY_SHIIRE) <> 0 Then
				apZeikomi(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apShohizei(KEY_SHIIRE)
			End If
		Case IRE_TENPO
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			apKingaku(IRE_TENPO) = 0
			apShohizei(IRE_TENPO) = 0
			apZeikomi(IRE_TENPO) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd Then
						'店舗が一致
						apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
						apShohizei(IRE_TENPO) = apShohizei(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
					End If
				End If
			Next
			If apShohizei(IRE_TENPO) <> 0 Then
				apZeikomi(IRE_TENPO) = apKingaku(IRE_TENPO) + apShohizei(IRE_TENPO)
			End If
		End Select
	Case 6	'店舗/月
		Select Case xKey
		Case IRE_HIDUKE
		Case KEY_SHIIRE
		Case IRE_TENPO
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			apKingaku(IRE_TENPO) = 0
			apShohizei(IRE_TENPO) = 0
			apZeikomi(IRE_TENPO) = 0
			For xIdx=0 To agShiireZeiCount - 1
				If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agShiireZeiData(SHIIREZEI_TENPOCD,xIdx)) = xTenpoCd Then
						'店舗が一致
						apKingaku(IRE_TENPO) = apKingaku(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
						apShohizei(IRE_TENPO) = apShohizei(IRE_TENPO) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
					End If
				End If
			Next
			If apShohizei(IRE_TENPO) <> 0 Then
				apZeikomi(IRE_TENPO) = apKingaku(IRE_TENPO) + apShohizei(IRE_TENPO)
			End If
		End Select
	Case 7	'仕入先/月
		Select Case xKey
		Case IRE_HIDUKE
		Case KEY_SHIIRE
			if agintGokeiTenpo = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計がOFFなら仕入先計で消費税の表示
				apKingaku(KEY_SHIIRE) = 0
				apShohizei(KEY_SHIIRE) = 0
				apZeikomi(KEY_SHIIRE) = 0
				For xIdx=0 To agShiireZeiCount - 1
					If CLng(agShiireZeiData(SHIIREZEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If CLng(agShiireZeiData(SHIIREZEI_SHIIRECD,xIdx)) = xShiireCd Then
							'仕入先が一致
							apKingaku(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_KINGAKU,xIdx))
							apShohizei(KEY_SHIIRE) = apShohizei(KEY_SHIIRE) + CLng(agShiireZeiData(SHIIREZEI_SHOHIZEI,xIdx))
						End If
					End If
				Next
				If apShohizei(KEY_SHIIRE) <> 0 Then
					apZeikomi(KEY_SHIIRE) = apKingaku(KEY_SHIIRE) + apShohizei(KEY_SHIIRE)
				End If
			End If
		Case IRE_TENPO
		End Select
	Case 8	'月
		Select Case xKey
		Case IRE_HIDUKE
		Case KEY_SHIIRE
		Case IRE_TENPO
		End Select
	End Select
End Sub


Sub asGetSeikyuShohizeiDenpyo(xZeeIdx,xKubun,xKingaku,xShohizei)
'************************************************************************
'*  関数名      : Sub asGetSeikyuShohizeiDenpyo()
'*  機能概要    : 明細金額、請求消費税の積み上げ
'************************************************************************
Dim xTempFlg
	If xKubun = 1 Then	'値引
		xTempFlg = -1
	Else
		xTempFlg = 1
	End If
	Select Case CInt(agZeeData(ZEE_SEIKYUZEITANI,xZeeIdx))
	Case 0	'明細
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		If apShohizei(KEY_DENPYO) <> 0 Then
			apShohizei(KEY_DENPYO) = xTempFlg * xShohizei
			apZeikomi(KEY_DENPYO) = apKingaku(KEY_DENPYO) + apShohizei(KEY_DENPYO)
		Else
			apShohizei(KEY_DENPYO) = 0
			apZeikomi(KEY_DENPYO) = 0
		End If
		'日付計
		apKingaku(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apKingaku(KEY_DENPYO)
		apShohizei(SEI_HIDUKE) = apShohizei(SEI_HIDUKE) + apShohizei(KEY_DENPYO)
		apZeikomi(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apShohizei(SEI_HIDUKE)
		'店舗計
		apKingaku(SEI_TENPO) = apKingaku(SEI_TENPO) + apKingaku(KEY_DENPYO)
		apShohizei(SEI_TENPO) = apShohizei(SEI_TENPO) + apShohizei(KEY_DENPYO)
		apZeikomi(SEI_TENPO) = apKingaku(SEI_TENPO) + apShohizei(SEI_TENPO)
	Case 1,2,3,4	'店舗/日,日,店舗/月,月
		apKingaku(KEY_DENPYO) = xTempFlg * xKingaku
		apShohizei(KEY_DENPYO) = 0
		apZeikomi(KEY_DENPYO) = 0
		'日付計
		apKingaku(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apKingaku(KEY_DENPYO)
		'店舗計
		apKingaku(SEI_TENPO) = apKingaku(SEI_TENPO) + apKingaku(KEY_DENPYO)
		'※消費税は個別計算。金額は積んでおく。
	End Select
End Sub


Sub asGetSeikyuShohizei(xZeeIdx,xTenpoCd,xHiduke,xKey)
'************************************************************************
'*  関数名      : Sub asGetSeikyuShohizei()
'*  機能概要    : 請求消費税の取得
'************************************************************************
Dim xIdx		'一時INDEX
Dim apSeikyuNo	'請求書番号
Dim xShohizei	'一時消費税額
	'asHTMLComment("asGetSeikyuShohizei(xZeeIdx," & xTenpoCd & "," & xHiduke & "," & xKey & ")")
	
	apSeikyuNo = CLng(agZeeData(ZEE_SEIKYUCD,xZeeIdx))
	Select Case CInt(agZeeData(ZEE_SEIKYUZEITANI,xZeeIdx))
	Case 0	'明細
	Case 1	'店舗/日
		Select Case xKey
		Case SEI_HIDUKE
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 日付計で消費税の表示
			apShohizei(SEI_HIDUKE) = 0
			apZeikomi(SEI_HIDUKE) = 0
			If agintGokeiTenpo = 0 Then
				For xIdx=0 To UBound(agSeikyuGokeiData,2)
					If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If agSeikyuGokeiData(SEIKYUKEI_HIDUKE,xIdx) = xHiduke Then
							If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
								'日付が一致
								xShohizei = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
								apShohizei(SEI_HIDUKE) = apShohizei(SEI_HIDUKE) + xShohizei
							End If
						End If
					End If
				Next
			Else
				If xTenpoCd = 0 Then
					xTenpoCd = 99999
				End If
				For xIdx=0 To UBound(agSeikyuGokeiData,2)
					If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If CLng(agSeikyuGokeiData(SEIKYUKEI_TENPOCD,xIdx)) = xTenpoCd Then
							If agSeikyuGokeiData(SEIKYUKEI_HIDUKE,xIdx) = xHiduke Then
								If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
									'店舗/日付が一致
									xShohizei = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
									apShohizei(SEI_HIDUKE) = apShohizei(SEI_HIDUKE) + xShohizei
								End If
							End If
						End If
					End If
				Next
			End If
			If apShohizei(SEI_HIDUKE) <> 0 Then
				apZeikomi(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apShohizei(SEI_HIDUKE)
			End If
		Case SEI_TENPO
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			apShohizei(SEI_TENPO) = 0
			apZeikomi(SEI_TENPO) = 0
			If xTenpoCd = 0 Then
				xTenpoCd = 99999
			End If
			For xIdx=0 To UBound(agSeikyuGokeiData,2)
				If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agSeikyuGokeiData(SEIKYUKEI_TENPOCD,xIdx)) = xTenpoCd Then
						If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
							'店舗が一致
							xShohizei = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
							apShohizei(SEI_TENPO) = apShohizei(SEI_TENPO) + xShohizei
						End If
					End If
				End If
			Next
			If apShohizei(SEI_TENPO) <> 0 Then
				apZeikomi(SEI_TENPO) = apKingaku(SEI_TENPO) + apShohizei(SEI_TENPO)
			End If
		End Select
	Case 2	'日
		Select Case xKey
		Case SEI_HIDUKE
			apShohizei(SEI_HIDUKE) = 0
			apZeikomi(SEI_HIDUKE) = 0
			If agintGokeiTenpo = 0 Then
				'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計がOFFなら日付計で消費税の表示
				For xIdx=0 To UBound(agSeikyuGokeiData,2)
					If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
						If agSeikyuGokeiData(SEIKYUKEI_HIDUKE,xIdx) = xHiduke Then
							If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
								'日付が一致
								xShohizei = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
								apShohizei(SEI_HIDUKE) = apShohizei(SEI_HIDUKE) + xShohizei
							End If
						End If
					End If
				Next
				If apShohizei(SEI_HIDUKE) <> 0 Then
					apZeikomi(SEI_HIDUKE) = apKingaku(SEI_HIDUKE) + apShohizei(SEI_HIDUKE)
				End If
			End If
		Case SEI_TENPO
			apShohizei(SEI_TENPO) = 0
			apZeikomi(SEI_TENPO) = 0
		End Select
	Case 3	'店舗/月
		Select Case xKey
		Case SEI_HIDUKE
			apShohizei(SEI_HIDUKE) = 0
			apZeikomi(SEI_HIDUKE) = 0
		Case SEI_TENPO
			apShohizei(SEI_TENPO) = 0
			apZeikomi(SEI_TENPO) = 0
			'@@@@@@@@@@@@@@@@@@@@@@@@@@ 店舗計で消費税の表示
			If xTenpoCd = 0 Then
				xTenpoCd = 99999
			End If
			For xIdx=0 To UBound(agSeikyuGokeiData,2)
				If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
					If CLng(agSeikyuGokeiData(SEIKYUKEI_TENPOCD,xIdx)) = xTenpoCd Then
						If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
							'店舗が一致
							xShohizei = CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
							apShohizei(SEI_TENPO) = apShohizei(SEI_TENPO) + xShohizei
						End If
					End If
				End If
			Next
			If apShohizei(SEI_TENPO) <> 0 Then
				apZeikomi(SEI_TENPO) = apKingaku(SEI_TENPO) + apShohizei(SEI_TENPO)
			End If
		End Select
	Case 4	'月
		Select Case xKey
		Case SEI_HIDUKE
			apShohizei(SEI_HIDUKE) = 0
			apZeikomi(SEI_HIDUKE) = 0
		Case SEI_TENPO
			apShohizei(SEI_TENPO) = 0
			apZeikomi(SEI_TENPO) = 0
		'Case SEI_TSUKI	'現在存在しない表示単位
		'	apKingaku(SEI_TSUKI) = 0
		'	apShohizei(SEI_TSUKI) = 0
		'	apZeikomi(SEI_TSUKI) = 0
		'	For xIdx=0 To UBound(agSeikyuGokeiData,2)
		'		If CLng(agSeikyuGokeiData(SEIKYUKEI_SEIKYUCD,xIdx)) = apSeikyuNo Then
		'			If agSeikyuGokeiData(SEIKYUKEI_KOUMOKU,xIdx) = "消費税" Then
		'				apKingaku(SEI_TSUKI) = apKingaku(SEI_TSUKI) + CLng(agSeikyuGokeiData(SEIKYUKEI_KINGAKU,xIdx))
		'				apShohizei(SEI_TSUKI) = apShohizei(SEI_TSUKI) + CLng(agSeikyuGokeiData(SEIKYUKEI_SHOHIZEI,xIdx))
		'			End If
		'		End If
		'	Next
		'	If apShohizei(SEI_TSUKI) <> 0 Then
		'		apZeikomi(SEI_TSUKI) = apKingaku(SEI_TSUKI) + apShohizei(SEI_TSUKI)
		'	End If
		End Select
	End Select
End Sub


function afSeikyushoHakkou
'************************************************************************
'*  関数名      : function afSeikyushoHakkou()
'*  版数        : 001
'*  機能概要    : 発行処理
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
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
	
	xSql = "UPDATE O_FC請求書 SET 発行区分 = 1"
	xSql = xSql & ",ユーザID = '" & Session("LogonID") & "'"
	xSql = xSql & ",更新日付 = '" & agstrSystemDate & "'"
	xSql = xSql & " WHERE O_FC請求書.企業CD = " & Session("wk_ComCD")
	xSql = xSql & " AND (O_FC請求書.請求書番号 IN (" & agstrSeikyuNo & "))"
	
	objConn.EXECUTE xSql,xRecCont
	if err<>0 then
		asHTMLComment(xSql)
		call asDisplayMsg(1080)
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
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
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


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/08/09 Ver 6.8.9 新規作成  by T.Yoshimura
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

