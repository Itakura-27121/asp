<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="./apcommon.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2001/04/16 Ver 001 版数を001とする  by 田中
'*                  : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*              　　: 2009/03/04 Ver 9.3.4  イートアンド対応 by 北原
'*          		: 2010/04/07 Rev 10.4.7 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'*　　　　　　　　　: 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'*					: 2012/12/25 Rev 12.12.25 帳票のポップアップ機能追加　by 渡邉
'*					: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'*                  : Rev 22.1.8 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 横尾
'************************************************************************
%>

<html>
<head>	
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(店舗単位)　プレビュー</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
    history.forward();
// ボタン有効化(ポップアップ表示時)
function asOpenerEnableButtons()
{
    opener.parent.fraCommand.asEnableButtons();
}
// ボタン有効化
function asEnableButtons()
{
    parent.fraCommand.asEnableButtons();        
}

//-->
</script>
<%
Response.Buffer = TRUE 
'グローバル定数定義
Const RPTSERVER_RPXNAME = "gsr090.rpx"
Const NOSELECT = "NOSELECT"
Const STR_CHIKUKEI = "地区合計"
Const STR_GYOTAIKEI = "業態合計"
Const STR_KIGYOKEI = "企業合計"
Const STR_SOUGOUKEI = "総 合 計"

'グローバルSession変数定義
Dim aglngKigyoCd			'引継企業CD
'グローバルRequest変数定義
Dim agstrShiireFrom			'引継仕入日From
Dim agstrShiireTo			'引継仕入日To
Dim agstrKikan				'期間
Dim agintTani				'出力単位 【地区：0  業態：1】
Dim agintChikuKei			'地区計 【有：0  無：1】
Dim agintSouGokei			'合計  【企業：0 総合計：1 企業/総合計：2 無：3】
Dim agintMeisai				'明細単位 【店舗:0 部門 :1 店舗/部門:2 無:3 仕入先：4 店舗/仕入先：5】
Dim agintShiirekei			'仕入先別集計 【有：0  有(自社仕入先CD優先)：1 無：2】
Dim agintKingkuKbn			'金額表示区分 【本部仕入金額：0  店舗仕入金額：1】
Dim agstrDaibunruiCd		'大分類CD
Dim aglngZeeKigyoCd			'FCジー企業CD
Dim agstrTenpoCd			'店舗CD
Dim agstrShiiresakiCd		'仕入先CD
Dim aglngCodeFrom			'検索条件：食材コードFrom
Dim aglngCodeTo				'検索条件：食材コードTo
Dim agstrName				'検索条件：食材名称
Dim apstrReqPop				'出力設定(0:通常 1:ポップアップ)

'グローバル変数定義
Dim agstrSystemDate			'システム日付
Dim agRecContBumon			'処理レコード件数（部門）
Dim agRecContTenpo			'処理レコード件数（店舗）
Dim agRecContKei			'処理レコード件数（合計）
Dim agRecContKigyokei		'処理レコード件数（企業合計）
Dim agRecContSoukei			'処理レコード件数（総合計）
Dim agRecContShiiresaki		'処理レコード件数（仕入先）
Dim agRecContTenShiire		'処理レコード件数（店舗/仕入先）
Dim agEnableButtons
	agEnableButtons = "<script language=""javascript"">" & vbCRLF
	agEnableButtons = agEnableButtons & "<!--" & vbCRLF
	agEnableButtons = agEnableButtons & "parent.fraCommand.asEnablePreviewButton();" & vbCRLF
	agEnableButtons = agEnableButtons & "//-->" & vbCRLF
	agEnableButtons = agEnableButtons & "</script>" & vbCRLF

'ActiveReport用変数（必ずグローバル）
Dim rptServer
Dim fName
Dim bHeaderAdded
	
Dim apTaisyoKigyo()
CONST COL_KIGYO=0
CONST COL_TENPO=1
CONST COL_MAX=1
	
Dim agstrKigyoKbn				'企業区分

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()

Dim xSqlKigyoTenpo
Dim xIdx

	'メイン
	Call asMain
	
Sub asMain()
'************************************************************************
'*  関数名      : Sub asMain()
'*  版数        : 001
'*  機能概要    : メイン処理
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/03/23 Ver 001 版数を001とする  by 田中
'*              : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*              : 2009/03/04 Ver 9.3.4  FC対応 by 北原
'************************************************************************
Dim xIdx
Dim xTempList
Dim xTenpo
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．セッションチェック
	If Not cfSessionChk Then Exit Sub
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．Request変数取得
	'システム日付
	agstrSystemDate = cfSetDatetime()
	'引継企業CD
	aglngKigyoCd = Session("WK_ComCD")

	agstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	agstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	
	apstrReqPop        = CInt(Trim(CStr(Request("hidPop"))))			'ポップアップ表示

	'引継仕入日From
	agstrShiireFrom = cfFormatDate(Request("ShiireFrom_Year"),Request("ShiireFrom_Month"),Request("ShiireFrom_Day"))				'引継仕入日To
	agstrShiireTo = cfFormatDate(Request("ShiireTo_Year"),Request("ShiireTo_Month"),Request("ShiireTo_Day"))
	'期間
	agstrKikan = Request("hidKikan")
	'出力単位 【地区：0  業態：1】
	agintTani = CInt(Request("radTani_T"))
	'地区計 【有：0  無：1】
	agintChikuKei = Request("rdoChiku")
	'合計  【企業：0 総合計：1 企業/総合計：2 無：3】
	agintSouGokei = Request("rdoGokei")
	'明細単位 【店舗:0 部門 :1 店舗/部門:2 無:3】
	If Request("rdoMeisai")="" Then
		agintMeisai = 0
	Else
		agintMeisai = Request("rdoMeisai")
	End If 
	'仕入先別集計 【有：0  有(自社仕入先CD優先)：1 無：2】
	agintShiirekei = Request("rdoShiirekei")
	'金額表示区分 【本部仕入金額：0  店舗仕入金額：1】
	agintKingkuKbn = CInt(Request("rdoKingakuKbn"))

	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If

	'FCジー企業CD
	if  (SESSION("PROCID") = "GSR090" or SESSION("PROCID") = "GSR093") then
		aglngZeeKigyoCd = 0
	else
		aglngZeeKigyoCd = Request("selKigyo")
	end if
	
	call asSetOutputKigyoTenpo()
	'大分類CD
	If Request("selDaibunruiList") = "" Then
		agstrDaibunruiCd = ""
	Else
		If Request("selDaibunruiList")(1) = NOSELECT Then
			agstrDaibunruiCd = ""
		Else
			agstrDaibunruiCd = Request("selDaibunruiList")
		End If
	End If
	'仕入先CD
	If Request("selShiiresakiList") = "" Then
		agstrShiiresakiCd = ""
	Else
		If Request("selShiiresakiList")(1) = NOSELECT Then
			agstrShiiresakiCd = ""
		Else
			agstrShiiresakiCd = Request("selShiiresakiList")
			xTempList = Split(agstrShiiresakiCd,",")
			For xIdx=0 To UBound(xTempList)
				If InStr(xTempList(xIdx),".") > 0 Then
					xTempList(xIdx) = Left(xTempList(xIdx), InStr(xTempList(xIdx),".") - 1)
				End If
			Next
			agstrShiiresakiCd = Join(xTempList,",")
		End If
	End If
	'食材コードFrom
	aglngCodeFrom = Request("txtCodeFrom")
	'食材コードTo
	aglngCodeTo = Request("txtCodeTo")
	'食材名称
	agstrName = Request("txtName")
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	' 操作監視履歴(開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(False,agstrSystemDate)
	End If
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．ワーク作成
	If Not(afCreateWkData) Then
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,agstrSystemDate)
		End If
		Call cfCloseDatabase
		Exit Sub
	End If
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９．DB接続解除
	Call cfCloseDatabase
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ９９９．レポート表示
	If Not(afOpenRpt) Then
		if PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(True,agstrSystemDate)
		End If
		Exit Sub
	End If

End Sub



Function afOpenRpt()
'************************************************************************
'*  関数名      : Function afOpenRpt()
'*  版数        : 001
'*  機能概要    : レポート表示
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2001/04/16 Ver 001 版数を001とする  by 田中
'*              : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'*　　　　　　　: 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'*				: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xobjSvf					'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
'	xSql = "SELECT * FROM WS_食材別仕入表"
'	xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
'	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
'	xSql = xSql & " ORDER BY 企業CD,FCジー企業CD,地区CD,BreakKey,店舗CD,部門CD"
'	xSql = xSql & ",CASE WHEN ISNUMERIC(仕入先CD)=1 THEN 0 ELSE 1 END,仕入先CD"
'	xSql = xSql & ",大分類CD,企業食材CD"

	xSql = "SELECT * "
	xSql = xSql & " ,RIGHT('000000000' + CONVERT(varchar,FCジー企業CD),9) + RIGHT('00000' + CONVERT(varchar,地区CD),5) AS 改ページキー"
	xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
	xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"
	xSql = xSql & " ORDER BY 企業CD,FCジー企業CD,地区CD,BreakKey,店舗CD,部門CD"
	xSql = xSql & ",部門名"
	xSql = xSql & ",CASE WHEN ISNUMERIC(仕入先CD)=1 THEN 0 ELSE 1 END,仕入先CD"
	xSql = xSql & ",大分類CD"
	xSql = xSql & ",大分類名"
	xSql = xSql & ",企業食材CD"
	'Call asHTMLDEBUGtextarea(agEnableButtons & "レポート表示", xSql, 140, 3, True)
	
	'アクティブレポート作成
	'★★★★ここから★★★★★
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	If agintMeisai = 4 Or agintMeisai = 5 Then
		'gsr090_2.xmlは部門がﾍｯﾀﾞｰ
		xobjSvf.pLayoutFileName = "gsr090_2.xml"
	Else
		'gsr090_1.xmlは仕入先がﾍｯﾀﾞｰ
		xobjSvf.pLayoutFileName = "gsr090_1.xml"
	End If
	xobjSvf.AddItemAssign "仕入先別集計", agintShiirekei
	xobjSvf.AddItemAssign "PROCID", SESSION("PROCID")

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
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	

	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		if apstrReqPop = 1 then
			Call SendActiveXHTML_PDF(True, "opener.parent.fraCommand.afPreview_Pop(1);")
%>
<script language="javascript">
<!--
    asOpenerEnableButtons();
    //-->
</script>
<%
		ELSE
			Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(1);")
 %>
<script language="javascript">
<!--
    asEnableButtons();
    //-->
</script>
<%
		End if
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
	'★★★★ここまで★★★★★
	'★★★★ここまで★★★★★
	
	afOpenRpt = True
	
End Function


Function afCreateWkData
'************************************************************************
'*  関数名      : Function afCreateWkData()
'*  版数        : 001
'*  機能概要    : レポート発行用のワーク作成
'*  引数        : 無し
'*  戻り値      : True:成功、False:エラー発生
'*  備考        :
'*  更新履歴    : 2006/09/19 Ver 6.9.19 FC対応 金額表示区分追加 ActiveReport2.0化 by T.Yoshimura
'*　　　　　　　: 2010/12/21 Rev 10.12.21 仕入先別、店舗/仕入先別出力を追加　by 神田
'************************************************************************
Dim xSql			'SQL文
Dim xTempData		'一時値

On Error Resume Next
	
	afCreateWkData = False
	
	'企業・店舗 Where句作成
	xSqlKigyoTenpo = ""
	if Session("PROCID") = "GSR090" then
		xSqlKigyoTenpo = xSqlKigyoTenpo & " WHERE 企業CD=" & apTaisyoKigyo(COL_KIGYO,0)
		xSqlKigyoTenpo = xSqlKigyoTenpo & " AND 店舗CD IN (" & apTaisyoKigyo(COL_TENPO,0) & ") "
	else
		For xIdx = 0 To ubound(apTaisyoKigyo,2)
			if xIdx = 0 then
				xSqlKigyoTenpo = xSqlKigyoTenpo & " WHERE ((企業CD=" & apTaisyoKigyo(COL_KIGYO,xIdx)
				xSqlKigyoTenpo = xSqlKigyoTenpo & " AND 店舗CD IN (" & apTaisyoKigyo(COL_TENPO,xIdx) & ")) "
				
			else
				xSqlKigyoTenpo = xSqlKigyoTenpo & " OR (企業CD=" & apTaisyoKigyo(COL_KIGYO,xIdx)
				xSqlKigyoTenpo = xSqlKigyoTenpo & " AND 店舗CD IN (" & apTaisyoKigyo(COL_TENPO,xIdx) & ")) "
			end if
		Next
				xSqlKigyoTenpo = xSqlKigyoTenpo & " ) "
	end if
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aglngKigyoCd, agstrTenpoCd, agstrKigyoKbn, "S_仕入日次実績F", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, false) Then
		'エラー
		call asDisplayMsg(99)
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr090")
		Exit Function
	End If
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ １．部門データ取得
	If agintMeisai = 1 or agintMeisai = 2 Then	'明細単位：部門 :1 店舗/部門:2
		xSql = afGetInsertSql(1)
		'Call asHTMLDEBUGtextarea(agEnableButtons & "部門データ取得", xSql, 140, 18, True)
		objConn.EXECUTE xSql,agRecContBumon
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(1)
			Exit Function
		End If
		If agRecContBumon=0 Then
			'asHTMLComment(xSql)
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ２．店舗データ取得
	If agintMeisai = 0 or agintMeisai = 2 Then	'明細単位：店舗:0 店舗/部門:2
		xSql = afGetInsertSql(2)
		'Call asHTMLDEBUGtextarea(agEnableButtons & "店舗データ取得", xSql, 140, 18, True)
		objConn.EXECUTE xSql,agRecContTenpo
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(2)
			Exit Function
		End If
		If agRecContTenpo=0 Then
			'asHTMLComment(xSql)
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆


	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ．仕入先データ取得
	If agintMeisai = 4 Or agintMeisai = 5 Then	'明細単位：仕入先:4 店舗/仕入先:5
		xSql = afGetInsertSql(6)
		objConn.EXECUTE xSql,agRecContShiiresaki
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(2)
			Exit Function
		End If
		If agRecContShiiresaki=0 Then
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	If agintMeisai = 5 Then	'明細単位：店舗/仕入先:5
		xSql = afGetInsertSql(6)
		objConn.EXECUTE xSql,agRecContTenShiire
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(2)
			Exit Function
		End If
		If agRecContShiiresaki=0 Then
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If	
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆

	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．合計用明細作成
	If agintChikuKei = 0 Then	'地区計：有：0
		xSql = afGetInsertSql(3)
		'Call asHTMLDEBUGtextarea(agEnableButtons & "合計用明細作成", xSql, 140, 18, True)
		objConn.EXECUTE xSql,agRecContKei
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(3)
			Exit Function
		End If
		If agRecContKei=0 Then
			'asHTMLComment(xSql)
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	Call csSetPGSTATUS_Bar(1)
	'☆☆☆　Satus表示　☆☆☆☆
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ４．企業合計用明細作成
	If agintSouGokei = 0 or agintSouGokei = 2 Then	'総合計：企業,企業/総合計：0,2
		xSql = afGetInsertSql(4)
		'Call asHTMLDEBUGtextarea(agEnableButtons & "企業合計用明細作成", xSql, 140, 18, True)
		objConn.EXECUTE xSql,agRecContKigyokei
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(4)
			Exit Function
		End If
		If agRecContKigyokei=0 Then
			'asHTMLComment(xSql)
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ５．総合計用明細作成
	If agintSouGokei = 1 or agintSouGokei = 2 Then	'総合計：総合計,企業/総合計：1,2
		xSql = afGetInsertSql(5)
		'Call asHTMLDEBUGtextarea(agEnableButtons & "総合計用明細作成", xSql, 140, 18, True)
		objConn.EXECUTE xSql,agRecContSoukei
		If err<>0 Then
			asHTMLComment(xSql)
			Call asDisplayMsg(5)
			Exit Function
		End If
		If agRecContSoukei=0 Then
			'asHTMLComment(xSql)
			Call asDisplayMsg(0)
			Exit Function
		End If
	End If
	
	afCreateWkData = True
	
End Function

Sub asSetOutputKigyoTenpo()
'************************************************************************
'*  関数名　　: Sub asSetOutputKigyoTenpo() 
'*  版数　　　: 001
'*  機能概要　: 出力対象企業/店舗の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/02 Ver 001 版数を001とする by 田中
'*  更新履歴　: 2017/03/08 No.16_096 食材別仕入表（店舗単位）プレビュー時のDBエラー対応(s-585) by 藤本
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xarrTempTenpo
	
	If InStr(Trim(CStr(Request("selTenpoList"))), "NOSELECT") <> 0 Then
		xarrTempTenpo = Request("selTenpoList")
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xarrTempTenpo, True, True, "", false) Then
			call csOutputLogTxt(err.number, "cfGetTenpoCSV(crw.asp):店舗CSV取得ｴﾗｰ", "Error","gsr090")
			call asErrorHTML(99)
		end if
		xarrTempTenpo = CStr(Replace(xarrTempTenpo, "'", ""))
		Select Case Right(Trim(CStr(Session("PROCID"))), 1)
			Case "0"	'★ 通常企業 ★
				'自企業のデータのみ出力
				Redim apTaisyoKigyo(COL_MAX,0)
				
				apTaisyoKigyo(COL_KIGYO,0) = aglngKigyoCd
				apTaisyoKigyo(COL_TENPO,0) = xarrTempTenpo
			Case "1","2"	'★ ｼﾞｰ、ｻﾞｰ ★
				xarrTempTenpo = Split(Trim(xarrTempTenpo), ",")
				if aglngZeeKigyoCd = "0" then
					For xIdx = 0 To UBound(xarrTempTenpo)
						Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
						apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
						apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
					Next
				else
					xJdx = 0
					For xIdx = 0 To UBound(xarrTempTenpo)

						if Clng(aglngZeeKigyoCd) = Clng(left(trim(xarrTempTenpo(xIdx)),8)) then
							Redim preserve apTaisyoKigyo(COL_MAX,xJdx)
						
							apTaisyoKigyo(COL_KIGYO,xJdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
							apTaisyoKigyo(COL_TENPO,xJdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
							xJdx = xJdx + 1
						end if
					Next
				end if
			Case "3"	'★ SVR ★
				'"選択無し"を選択 ⇒ 全店舗を対象					
				xarrTempTenpo = Split(Trim(xarrTempTenpo), ",")
				
				For xIdx = 0 To UBound(xarrTempTenpo)
					Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
					apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
					apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
				Next
		End Select
	else	
		Select Case Right(Trim(CStr(Session("PROCID"))), 1)
			Case "0"	'★ 通常企業 ★
				'自企業のデータのみ出力
				Redim apTaisyoKigyo(COL_MAX,0)
				
				apTaisyoKigyo(COL_KIGYO,0) = aglngKigyoCd
				apTaisyoKigyo(COL_TENPO,0) = Request("selTenpoList")
										
			Case "1","2","3"	'★ SVR ★
				xarrTempTenpo = Split(Trim(CStr(Request("selTenpoList"))),",")
				For xIdx = 0 To UBound(xarrTempTenpo)
					Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
					apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
					apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
				Next
		End Select
	end if
End Sub

Function afGetInsertSql(xType)
'************************************************************************
'*  関数名      : afGetInsertSql()
'*  機能概要    : SQLの取得
'*  引数        : xType : 1:部門データ取得,2:店舗データ取得,3:合計用明細作成,4:企業合計用明細作成,5:総合計用明細作成
'*　　　　　　　　　　　: 6:仕入先データ取得
'*  戻り値      : INSERT用SQL
'*	更新履歴	: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
			
'	Dim xMsg
'	xMsg = "システム日付=" & agstrSystemDate & vbCRLF
'	xMsg = xMsg & "引継企業CD=" & aglngKigyoCd & vbCRLF
'	xMsg = xMsg & "引継仕入日From=" & agstrShiireFrom & vbCRLF
'	xMsg = xMsg & "引継仕入日To=" & agstrShiireTo & vbCRLF
'	xMsg = xMsg & "期間=" & agstrKikan & vbCRLF
'	xMsg = xMsg & "出力単位=" & agintTani & vbCRLF
'	xMsg = xMsg & "明細単位=" & agintMeisai & vbCRLF
'	xMsg = xMsg & "地区計=" & agintChikuKei & vbCRLF
'	xMsg = xMsg & "仕入先別集計=" & agintShiirekei & vbCRLF
'	xMsg = xMsg & "合計=" & agintSouGokei & vbCRLF
'	xMsg = xMsg & "金額表示区分=" & agintKingkuKbn & vbCRLF
'	xMsg = xMsg & "食材大分類=" & agstrDaibunruiCd & vbCRLF
'	xMsg = xMsg & "FCジー企業CD=" & aglngZeeKigyoCd & vbCRLF
'	xMsg = xMsg & "店舗CD=" & agstrTenpoCd & vbCRLF
'	xMsg = xMsg & "仕入先CD=" & agstrShiiresakiCd & vbCRLF
'	xMsg = xMsg & "コードFrom=" & aglngCodeFrom & vbCRLF
'	xMsg = xMsg & "コードTo=" & aglngCodeTo & vbCRLF
'	xMsg = xMsg & "名称=" & agstrName
'	Call asHTMLDEBUGtextarea(agEnableButtons & "Request変数", xMsg, 140, 18, True)
	
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@ グループ化用項目BreakKeyについてメモ                                         @
'@                                                                              @
'@  999999999.99999.99999                                                       @
'@  (企業CD).(店舗CD).(部門CD)                                                  @
'@                                                                              @
'@   企業CD   : FCジー企業CDor000000000。FCジー企業CDは数値8桁。余りは0埋め。   @
'@              自企業は000000000。                                             @
'@              合計行は999999999。                                             @
'@   店舗CD   : 店舗CDor99999。店舗CDは数値4桁。余りは0埋め。                   @
'@              合計行は99999。                                                 @
'@   部門CD   : 部門CDor99999。部門CDは数値4桁。余りは0埋め。                   @
'@              合計行は99999。                                                 @
'@                                                                              @
'@   ex1)部門データ取得     : 012345678.00123.00003                             @
'@   ex2)店舗データ取得     : 012345678.00123.99999                             @
'@   ex3)合計用明細作成     : 012345678.99999.99999                             @
'@   ex4)企業合計用明細作成 : 012345678.99999.99999                             @
'@   ex5)総合計用明細作成   : 999999999.99999.99999                             @
'@   ex6)自企業部門データ   : 000000000.00123.00003                             @
'@   ex7)仕入先データ   　　: 012345678.00123.00003                             @
'@                                                                              @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
	
	Select Case xType
	Case 1	'部門データ取得
		afGetInsertSql = afGetInsertSql2(1)
	Case 2	'店舗データ取得
		If agRecContBumon > 0 Then
			xSql = "INSERT INTO SVS_食材別仕入表 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",BreakKey"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & ") SELECT SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,99999,''"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",RIGHT('000000000' + CONVERT(varchar,FCジー企業CD),9)"
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,店舗CD),5)+'.99999'"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"

			afGetInsertSql = xSql
		Else
			afGetInsertSql = afGetInsertSql2(2)
		End If

	Case 6	'仕入先データ取得
		If agRecContShiiresaki > 0 Then
			xSql = "INSERT INTO SVS_食材別仕入表 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",BreakKey"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & ") SELECT SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
			xSql = xSql & ",99999,ASPIT仕入先CD,'',FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",RIGHT('000000000' + CONVERT(varchar,FCジー企業CD),9)"
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,店舗CD),5)+'.99999'"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrSystemDate & "'"
			xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名"
			xSql = xSql & ",部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"

			afGetInsertSql = xSql
		Else
			afGetInsertSql = afGetInsertSql2(6)
		End If

	Case 3	'合計用明細作成
		If agRecContBumon > 0 or agRecContTenpo > 0 or agRecContShiiresaki > 0 or agRecContTenShiire > 0 Then
			xSql = "INSERT INTO SVS_食材別仕入表 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",BreakKey"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & ") SELECT SESSIONID,作成日時,企業CD,地区CD,地区名"
			If agintMeisai < 4 Then
			'明細単位が、店舗・部門・店舗/部門・無(部門CDが99999)
				Select Case agintTani
				Case 0	'地区
					xSql = xSql & ",99999,'" & STR_CHIKUKEI & "',99999,''"
				Case 1	'業態
					xSql = xSql & ",99999,'" & STR_GYOTAIKEI & "',99999,''"
				End Select
				xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			Else
			'明細単位が、仕入先・店舗/仕入先(仕入CDが99999)
				Select Case agintTani
				Case 0	'地区
					xSql = xSql & ",99999,'" & STR_CHIKUKEI & "',部門CD,部門名"
				Case 1	'業態
					xSql = xSql & ",99999,'" & STR_GYOTAIKEI & "',部門CD,部門名"
				End Select
				xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",99999,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			End If
			xSql = xSql & ",RIGHT('000000000' + CONVERT(varchar,FCジー企業CD),9)+'.99999.99999'"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrSystemDate & "'"
			If agRecContTenpo > 0 Then
				xSql = xSql & " AND 部門CD=99999"
			End If
			If agRecContTenShiire > 0 Then
				xSql = xSql & " AND 仕入先CD=99999"
			End If
			xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD,地区CD,地区名"
			If agintMeisai > 3 Then
			'明細単位が、仕入先・店舗/仕入先(仕入CDが99999)
				xSql = xSql & ",部門CD,部門名"
			End If
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"


			afGetInsertSql = xSql
		Else
			afGetInsertSql = afGetInsertSql2(3)
		End If
	Case 4	'企業合計用明細作成
		If agRecContBumon > 0 or agRecContTenpo > 0 or agRecContShiiresaki > 0 or agRecContTenShiire > 0 or agRecContKei > 0 Then
			xSql = "INSERT INTO SVS_食材別仕入表 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",BreakKey"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"			
			xSql = xSql & ") SELECT SESSIONID,作成日時,企業CD"
			If agintMeisai < 4 Then
			'明細単位が、店舗・部門・店舗/部門・無(部門CDが99999)
				xSql = xSql & ",99999,'" & STR_KIGYOKEI & "',99999,'" & STR_KIGYOKEI & "',99999,''"
				xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			Else
			'明細単位が、仕入先・店舗/仕入先(仕入CDが99999)
				xSql = xSql & ",99999,'" & STR_KIGYOKEI & "',99999,'" & STR_KIGYOKEI & "',部門CD,部門名"
				xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",99999,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			End If
			xSql = xSql & ",RIGHT('000000000' + CONVERT(varchar,FCジー企業CD),9)+'.99999.99999'"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"
			xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrSystemDate & "'"
			If agRecContKei > 0 Then
				xSql = xSql & " AND 店舗CD=99999"
			Else
				If agRecContTenpo > 0 Then
					xSql = xSql & " AND 部門CD=99999"
				Else
					If agRecContTenShiire > 0 Then
						xSql = xSql & " AND 仕入先CD=99999"
					End If
				End If
			End If
			xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD"
			xSql = xSql & ",部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",企業CDL,企業名称L,企業名称R"

			afGetInsertSql = xSql
		Else
			afGetInsertSql = afGetInsertSql2(4)
		End If
	Case 5	'総合計用明細作成
		If agRecContBumon > 0 or agRecContTenpo > 0 or agRecContShiiresaki > 0 or agRecContTenShiire > 0 or agRecContKei > 0 or agRecContKigyokei > 0 Then
			xSql = "INSERT INTO SVS_食材別仕入表 ("
			xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
			xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
			xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
			xSql = xSql & ",BreakKey"
			xSql = xSql & ",企業CDL,企業名称L"
			xSql = xSql & ") SELECT SESSIONID,作成日時,企業CD"
			If agintMeisai < 4 Then
			'明細単位が、店舗・部門・店舗/部門・無(部門CDが99999)
				xSql = xSql & ",99999,'" & STR_SOUGOUKEI & "',99999,'" & STR_SOUGOUKEI & "',99999,''"
				xSql = xSql & ",大分類CD,大分類名,MIN(中分類CD),企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,999999999,'" & STR_SOUGOUKEI & "',期間,出力区分"
			Else
			'明細単位が、仕入先・店舗/仕入先(仕入CDが99999)
				xSql = xSql & ",99999,'" & STR_SOUGOUKEI & "',99999,'" & STR_SOUGOUKEI & "',部門CD,部門名"
				xSql = xSql & ",大分類CD,大分類名,MIN(中分類CD),企業食材CD,食材名"
				xSql = xSql & ",SUM(仕入数量),SUM(合計金額)"
				xSql = xSql & ",99999,ASPIT仕入先CD,仕入先名,999999999,'" & STR_SOUGOUKEI & "',期間,出力区分"
			End If
			xSql = xSql & ",'999999999.99999.99999'"
			xSql = xSql & ",企業CDL,企業名称L"
			xSql = xSql & " FROM SVS_食材別仕入表 WITH(NOLOCK)"
			xSql = xSql & " WHERE SESSIONID='" & Session.SessionID & "' AND 作成日時='" & agstrSystemDate & "'"
			If agRecContKigyokei > 0 Then
				xSql = xSql & " AND 地区CD=99999"
			Else
				If agRecContKei > 0 Then
					xSql = xSql & " AND 店舗CD=99999"
				Else
					If agRecContTenpo > 0 Then
						xSql = xSql & " AND 部門CD=99999"
					Else
						If agRecContTenShiire > 0 Then
							xSql = xSql & " AND 仕入先CD=99999"
						End If
					End If
				End If
			End If
			xSql = xSql & " GROUP BY SESSIONID,作成日時,企業CD"
			If agintMeisai >= 4 Then
			    xSql = xSql & ",部門CD,部門名"
            End If
			xSql = xSql & ",大分類CD,大分類名,企業食材CD,食材名"
			If agintMeisai < 4 Then
			    xSql = xSql & ",仕入先CD"
            End If
			xSql = xSql & ",ASPIT仕入先CD,仕入先名,期間,出力区分"
			xSql = xSql & ",企業CDL,企業名称L"
    			
			afGetInsertSql = xSql
		Else
			afGetInsertSql = afGetInsertSql2(5)
		End If
	End Select
End Function


Function afGetInsertSql2(xType)
'************************************************************************
'*  関数名      : afGetInsertSql2()
'*  機能概要    : SQLの取得
'*  引数        : xType : 1:部門データ取得,2:店舗データ取得,3:合計用明細作成,4:企業合計用明細作成,5:総合計用明細作成
'*　　　　　　　　　　　: 6:仕入先データ取得
'*  戻り値      : INSERT用SQL
'*	更新履歴	: 2018/09/18 Rev 12.12.20 No.18_037 レスポンス改善(s-867)　by 松尾み
'************************************************************************
Dim xSql
Dim xKigyoCd
Dim xTemp
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ INSERT対象
	xSql = "INSERT INTO SVS_食材別仕入表 ("
	xSql = xSql & "SESSIONID,作成日時,企業CD,地区CD,地区名,店舗CD,店舗名,部門CD,部門名"
	xSql = xSql & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
	xSql = xSql & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
	xSql = xSql & ",BreakKey"
	xSql = xSql & ",企業CDL,企業名称L,企業名称R"
	xSql = xSql & ") "
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ SELECT対象
	'★★★SESSIONID
	xSql = xSql & "SELECT " & Session.SessionID
	'★★★作成日時
	xSql = xSql & ",'" & agstrSystemDate & "'"
	'★★★企業CD,企業名
	xSql = xSql & "," & aglngKigyoCd
	
	'★★★地区CD,地区名
	'★★★店舗CD,店舗名,
	'★★★部門CD,部門名
	Select Case xType
	Case 1	'部門データ取得
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称"
		Case 1	'業態
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称"
		End Select
		xSql = xSql & ",S_仕入日次実績F.店舗CD,M_店舗.店舗名称"
		xSql = xSql & ",S_仕入日次実績F.部門CD,ISNULL(M_部門.部門名称,'')"
	Case 2	'店舗データ取得
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称"
		Case 1	'業態
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称"
		End Select
		xSql = xSql & ",S_仕入日次実績F.店舗CD,M_店舗.店舗名称"
		xSql = xSql & ",99999,''"

	Case 6	'仕入データ取得
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称"
		Case 1	'業態
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称"
		End Select
		xSql = xSql & ",S_仕入日次実績F.店舗CD,M_店舗.店舗名称"
		'*** 部門集計 ***
		If agintShiirekei = 0 Then
			'「有」の場合は部門表示
			xSql = xSql & ",CASE WHEN S_仕入日次実績F.部門CD = 0 THEN 99999 ELSE S_仕入日次実績F.部門CD END AS 部門CD"
			xSql = xSql & ",ISNULL(M_部門.部門名称,'')"
		Else
			'「無」の場合は部門非表示
			xSql = xSql & ",99999 AS 部門CD"
			xSql = xSql & ",'' AS 部門名"
		End If

	Case 3	'合計用明細作成
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & ",M_店舗.地区CD,M_地区.地区名称,99999,'" & STR_CHIKUKEI & "'"
		Case 1	'業態
			xSql = xSql & ",M_店舗.業態CD,M_業態.業態名称,99999,'" & STR_GYOTAIKEI & "'"
		End Select
		If agintMeisai < 4 Then
		'明細単位が、店舗・部門・店舗/部門・無
			xSql = xSql & ",99999,''"
		Else
		'明細単位が、仕入先・店舗/仕入先
			'*** 部門集計 ***
			If agintShiirekei = 0 Then
				'「有」の場合は部門表示
				xSql = xSql & ",CASE WHEN S_仕入日次実績F.部門CD = 0 THEN 99999 ELSE S_仕入日次実績F.部門CD END AS 部門CD"
				xSql = xSql & ",ISNULL(M_部門.部門名称,'')"
			Else
				'「無」の場合は部門非表示
				xSql = xSql & ",99999 AS 部門CD"
				xSql = xSql & ",'' AS 部門名"
			End If
		End If
	Case 4	'企業合計用明細作成
		xSql = xSql & ",99999,'" & STR_KIGYOKEI & "'"	'地区CD,地区名称
		xSql = xSql & ",99999,'" & STR_KIGYOKEI & "'"	'店舗CD,店舗名称
		If agintMeisai < 4 Then
		'明細単位が、店舗・部門・店舗/部門・無
			xSql = xSql & ",99999,''"			'部門CD,部門名称
		Else
		'明細単位が、仕入先・店舗/仕入先
			'*** 部門集計 ***
			If agintShiirekei = 0 Then
				'「有」の場合は部門表示
				xSql = xSql & ",CASE WHEN S_仕入日次実績F.部門CD = 0 THEN 99999 ELSE S_仕入日次実績F.部門CD END AS 部門CD"
				xSql = xSql & ",ISNULL(M_部門.部門名称,'')"
			Else
				'「無」の場合は部門非表示
				xSql = xSql & ",99999 AS 部門CD"
				xSql = xSql & ",'' AS 部門名"
			End If
		End If
	Case 5	'総合計用明細作成
		xSql = xSql & ",99999,'" & STR_SOUGOUKEI & "'"	'地区CD,地区名称
		xSql = xSql & ",99999,'" & STR_SOUGOUKEI & "'"	'店舗CD,店舗名称
		If agintMeisai < 4 Then
		'明細単位が、店舗・部門・店舗/部門・無
			xSql = xSql & ",99999,''"			'部門CD,部門名称
		Else
		'明細単位が、仕入先・店舗/仕入先
			'*** 部門集計 ***
			If agintShiirekei = 0 Then
				'「有」の場合は部門表示
				xSql = xSql & ",CASE WHEN S_仕入日次実績F.部門CD = 0 THEN 99999 ELSE S_仕入日次実績F.部門CD END AS 部門CD"
				xSql = xSql & ",ISNULL(M_部門.部門名称,'')"
			Else
				'「無」の場合は部門非表示
				xSql = xSql & ",99999 AS 部門CD"
				xSql = xSql & ",'' AS 部門名"
			End If
		End If
	End Select
		
	'★★★大分類CD,大分類名,中分類CD,企業食材CD,食材名
	xSql = xSql & ",M_企業食材.大分類CD"
	xSql = xSql & ",M_大分類.大分類名称"
	If xType = 5 Then	'総合計用明細作成
		xSql = xSql & ",MIN(M_企業食材.中分類CD)"
	Else
		xSql = xSql & ",M_企業食材.中分類CD"
	End If
	xSql = xSql & ",S_仕入日次実績F.企業食材CD"
	xSql = xSql & ",M_企業食材.企業食材名称"
	
	'★★★仕入数量,合計金額
	xSql = xSql & ",SUM(S_仕入日次実績F.仕入実績数量)"
	If agstrKigyoKbn <> 4 AND agintKingkuKbn = 0 Then
		'本部金額使用
		xSql = xSql & ",SUM(S_仕入日次実績F.仕入実績金額)"
	Else
		'店舗金額使用
		xSql = xSql & ",SUM(S_仕入日次実績F.店舗仕入実績金額)"
	End If
	
	'★★★仕入先CD,ASPIT仕入先CD,仕入先名
	If xType <> 6 Then
	'明細単位が、店舗・部門・店舗/部門・無
'		If xType < 3 Then
			Select Case agintShiirekei
			Case 0	'有
				xSql = xSql & ",S_仕入日次実績F.仕入先CD"
			Case 1	'有（自社仕入先コード）
				xSql = xSql & ",CASE M_企業仕入先.自社仕入先CD WHEN '' THEN CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD)"
				xSql = xSql & " ELSE ISNULL(M_企業仕入先.自社仕入先CD,CONVERT(varchar,S_仕入日次実績F.仕入先CD)) END"
			Case 2	'無
				xSql = xSql & ",'99999999'"
			End Select
'		Else
'		'地区計・総合計の時
'			xSql = xSql & ",'99999999'"
'		End If
	Else
	'明細単位が、仕入先・店舗/仕入先
		xSql = xSql & ",S_仕入日次実績F.仕入先CD"
	End If
	xSql = xSql & ",S_仕入日次実績F.仕入先CD,M_企業仕入先.仕入先略称"
	
	'★★★FCジー企業CD,FCジー企業名称
	If xType = 5 Then	'総合計用明細作成
		xSql = xSql & ",999999999,'" & STR_SOUGOUKEI & "'"
		xKigyoCd = aglngKigyoCd
	Else
		If aglngZeeKigyoCd = "0" Then
			'企業指定：選択なし（自企業＆FCジー企業）
			xSql = xSql & ",(CASE S_仕入日次実績F.企業CD WHEN " & aglngKigyoCd & " THEN 0 ELSE"
			xSql = xSql & " S_仕入日次実績F.企業CD END)"
			xSql = xSql & ",(CASE S_仕入日次実績F.企業CD WHEN " & aglngKigyoCd & " THEN '' ELSE "
			xSql = xSql & "(SELECT 企業略称 FROM M_企業 WITH(NOLOCK) WHERE 企業CD=S_仕入日次実績F.企業CD) END)"
		ElseIf aglngZeeKigyoCd = "" or Trim(aglngZeeKigyoCd) = Trim(aglngKigyoCd) Then
			'企業指定：自企業
			xKigyoCd = aglngKigyoCd
			xSql = xSql & ",0,''"
		Else
			'企業指定：FCジー企業
			xKigyoCd = aglngZeeKigyoCd
			xSql = xSql & "," & aglngZeeKigyoCd
			xSql = xSql & ",(SELECT 企業略称 FROM M_企業 WITH(NOLOCK) WHERE 企業CD=" & aglngZeeKigyoCd & ")"
		End If
	End If
	
	'★★★期間
	xSql = xSql & ",'" & agstrKikan & "'"
	
	'★★★出力区分
	If xType = 4 or xType = 5 Then	'企業合計用明細作成,総合計用明細作成
		xSql = xSql & ",''"
	Else
		'総合計用明細作成 以外
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & ",'地区名'"
		Case 1	'業態
			xSql = xSql & ",'業態名'"
		End Select
	End If
	
	'★★★BreakKey
	If xType = 5 Then	'総合計用明細作成
		xSql = xSql & ",'999999999.99999.99999'"
	Else
		If aglngZeeKigyoCd = "0" Then
			'企業指定：選択なし（自企業＆FCジー企業）
			xSql = xSql & ",(CASE S_仕入日次実績F.企業CD WHEN " & aglngKigyoCd & " THEN '000000000' ELSE"
			xSql = xSql & " RIGHT('000000000' + CONVERT(varchar,S_仕入日次実績F.企業CD),9) END)"
		ElseIf aglngZeeKigyoCd = "" or Trim(aglngZeeKigyoCd) = Trim(aglngKigyoCd) Then
			'企業指定：自企業
			xSql = xSql & ",'000000000'"
		Else
			'企業指定：FCジー企業
			xSql = xSql & ",RIGHT('000000000" & aglngZeeKigyoCd & "' ,9)"
		End If
		Select Case xType
		Case 1	'部門データ取得
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,S_仕入日次実績F.店舗CD),5)"
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,S_仕入日次実績F.部門CD),5)"
		Case 2	'店舗データ取得
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,S_仕入日次実績F.店舗CD),5)+'.99999'"
		Case 6	'仕入先データ取得
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,S_仕入日次実績F.店舗CD),5)"
			xSql = xSql & "+'.'+RIGHT('0000' + CONVERT(varchar,S_仕入日次実績F.仕入先CD),5)"
		Case 3	'合計用明細作成
			xSql = xSql & "+'.99999.99999'"
		Case 4	'企業合計用明細作成
			xSql = xSql & "+'.99999.99999'"

		End Select
	End If

	xSql = xSql & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSql = xSql & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
	If xType = 5 Then
		xSql = xSql & ", '' AS 企業表示R"
	else
		xSql = xSql & ", " & xstrItemKigyoDisp_R & " AS 企業表示R"
	end if
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ FROM対象
	xSql = xSql & " FROM "
	xSql = xSql & "(SELECT * FROM S_仕入日次実績F WITH(NOLOCK)"
	xSql = xSql & xSqlKigyoTenpo
	xSql = xSql & " AND 仕入日 BETWEEN '" & agstrShiireFrom & "' AND '" & agstrShiireTo & "'"
	xSql = xSql & ") AS S_仕入日次実績F"
	xSql = xSql & " INNER JOIN M_店舗 WITH(NOLOCK)"
	xSql = xSql & " ON M_店舗.企業CD=S_仕入日次実績F.企業CD"
	xSql = xSql & " AND M_店舗.店舗CD=S_仕入日次実績F.店舗CD"
	xSql = xSql & " LEFT JOIN"
	xSql = xSql & " (SELECT * FROM M_企業食材 WITH(NOLOCK) "
	xTemp = "WHERE"

	If aglngZeeKigyoCd <> "0" Then
		xSql = xSql & " " & xTemp & " 企業CD=" & xKigyoCd
		xTemp = "AND"
	End If
	If agstrDaibunruiCd <> "" Then
		xSql = xSql & " " & xTemp & " 大分類CD IN (" & agstrDaibunruiCd & ")"
		xTemp = "AND"
	End If
	If aglngCodeFrom <> "" Then
		xSql = xSql & " " & xTemp & " 企業食材CD >= '" & aglngCodeFrom & "'"
		xTemp = "AND"
	End If
	If aglngCodeTo <> "" Then
		xSql = xSql & " " & xTemp & " 企業食材CD <= '" & aglngCodeTo & "'"
		xTemp = "AND"
	End If
	If agstrName <> "" Then
		xSql = xSql & " " & xTemp & " 企業食材名称 LIKE '%" & agstrName & "%'"
		xTemp = "AND"
	End If
	xSql = xSql & ") M_企業食材"
	xSql = xSql & " ON M_企業食材.企業CD=S_仕入日次実績F.企業CD"
	xSql = xSql & " AND M_企業食材.企業食材CD=S_仕入日次実績F.企業食材CD"
	xSql = xSql & " INNER JOIN M_大分類 WITH(NOLOCK)"
	xSql = xSql & " ON M_大分類.企業CD=S_仕入日次実績F.企業CD"
	xSql = xSql & " AND M_大分類.大分類CD=M_企業食材.大分類CD"
	Select Case xType
	Case 1,6	'部門データ取得
		xSql = xSql & " LEFT JOIN M_部門 WITH(NOLOCK)"
		xSql = xSql & " ON M_部門.企業CD=S_仕入日次実績F.企業CD"
		xSql = xSql & " AND M_部門.店舗CD=S_仕入日次実績F.店舗CD"
		xSql = xSql & " AND M_部門.部門CD=S_仕入日次実績F.部門CD"
	End Select
	If xType <> 4 And xType <> 5 Then	'企業合計用明細作成,総合計用明細作成 以外
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & " INNER JOIN M_地区 WITH(NOLOCK) ON M_地区.企業CD=M_店舗.企業CD AND M_地区.地区CD=M_店舗.地区CD"
		Case 1	'業態
			xSql = xSql & " INNER JOIN M_業態 WITH(NOLOCK) ON M_業態.企業CD=M_店舗.企業CD AND M_業態.業態CD=M_店舗.業態CD"
		End Select
	End If
	xSql = xSql & " INNER JOIN M_企業仕入先 WITH(NOLOCK)"
	xSql = xSql & " ON M_企業仕入先.企業CD=S_仕入日次実績F.企業CD"
	xSql = xSql & " AND M_企業仕入先.仕入先CD=S_仕入日次実績F.仕入先CD"
	xSql = xSql & xstrJoinSql
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ WHERE 条件
	If agstrShiiresakiCd <> "" Then
		xSql = xSql & " WHERE M_企業仕入先.仕入先CD IN (" & agstrShiiresakiCd & ")"
	End If
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ GROUP BY対象
	Select Case xType
	Case 1,2,3,6	'部門データ取得,店舗データ取得,合計用明細作成
		Select Case agintTani
		Case 0	'地区
			xSql = xSql & " GROUP BY S_仕入日次実績F.企業CD,M_店舗.地区CD,M_地区.地区名称"
		Case 1	'業態
			xSql = xSql & " GROUP BY S_仕入日次実績F.企業CD,M_店舗.業態CD,M_業態.業態名称"
		End Select
		xSql = xSql & ",M_企業食材.大分類CD,M_大分類.大分類名称,M_企業食材.中分類CD"
	Case 4	'企業合計用明細作成
		xSql = xSql & " GROUP BY S_仕入日次実績F.企業CD,M_企業食材.大分類CD,M_大分類.大分類名称,M_企業食材.中分類CD"
	Case 5	'総合計用明細作成
		xSql = xSql & " GROUP BY M_企業食材.大分類CD,M_大分類.大分類名称"
	End Select
	xSql = xSql & ",S_仕入日次実績F.企業食材CD,M_企業食材.企業食材名称"
	If xType = 1 or xType = 2 or xType = 6 Then
		'部門データ取得 or 店舗データ取得
		xSql = xSql & ",S_仕入日次実績F.店舗CD,M_店舗.店舗名称"
	End If
	If xType = 1 Then
		'部門データ取得
		xSql = xSql & ",S_仕入日次実績F.部門CD,M_部門.部門名称"
	ElseIf xType = 6 Then
		'部門データ取得
		'*** 部門集計 ***
		If agintShiirekei = 0 Then
			'「有」の場合は部門表示
			xSql = xSql & ",S_仕入日次実績F.部門CD,M_部門.部門名称"
		Else
			'「無」の場合は部門非表示
			xSql = xSql & ""
		End If
	End If
	
	If agintMeisai < 4 Then
	'明細単位が、店舗・部門・店舗/部門・無
		Select Case agintShiirekei
		Case 0	'有
			xSql = xSql & ",S_仕入日次実績F.仕入先CD"
		Case 1	'有（自社仕入先コード）
			xSql = xSql & ",CASE M_企業仕入先.自社仕入先CD WHEN '' THEN CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD)"
			xSql = xSql & " ELSE ISNULL(M_企業仕入先.自社仕入先CD,CONVERT(varchar,S_仕入日次実績F.仕入先CD)) END"
		End Select
	Else
	'明細単位が、仕入先・店舗/仕入先
		xSql = xSql & ",S_仕入日次実績F.仕入先CD"
	End If
	xSql = xSql & ",S_仕入日次実績F.仕入先CD,M_企業仕入先.仕入先略称"

	if xstrItemKigyoCD_L <> "NULL" then
		xSql = xSql & ", " & xstrItemKigyoCD_L
	end if
	if xstrItemKigyoNM_L <> "NULL" then
		xSql = xSql & ", " & xstrItemKigyoNM_L
	end if
	if xstrItemKigyoDisp_R <> "NULL" and xType <> 5 then
		xSql = xSql & ", " & xstrItemKigyoDisp_R
	end if		

	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ 返却
	afGetInsertSql2 = xSql

End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/27 Ver 6.9.27 検索条件追加 ActiveReport2.0化 FC対応 by T.Yoshimura
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

%>
<script language="javascript">
<!--
    asEnableButtons();

//-->
</script>
<%

	Select Case apintMsgCd
	Case 0
		apstrMsg = "検索データはありませんでした"
	Case 1,2,3,4,5
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	End Select
	
%>
<%if apstrReqPop <> 1 then %>
<body onload="parent.fraCommand.asEnableButtons();">
<%End if  %>
<%if apstrReqPop <> 0 then %>
<body onload="opener.parent.fraCommand.asEnableButtons();">
<%End if  %>
    <table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0"
    <tr>
        <td NOWRAP ALIGN="center">
	        <font color="red"><strong><%=apstrMsg%></strong></font><!--<%=apintMsgCd%>-->
        </td>
    </tr>
    </table>
</body>
<!-- <% =Err.Number %> : <% =Err.Description %> -->
</html>
<%
End Sub
%>

