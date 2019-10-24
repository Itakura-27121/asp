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
'*  ファイル名      : crw.asp
'*  版数            : 001
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2006/09/28 Ver 001 版数を001とする  by 山村
'*                  : 2009/03/03 Ver 9.3.3  イートアンド対応 by 北原
'*          		: 2010/04/02 Rev 10.4.2 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<title>食材別仕入表(仕入先単位)プレビュー</title>
</head>

<script Language="JavaScript">
<!--
// ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
<%
Response.Buffer = TRUE 
'グローバル定数定義
Const NOSELECT = "NOSELECT"
Const STR_KIGYOKEI = "企業合計"
Const STR_SOUGOUKEI = "総 合 計"

'グローバルSession変数定義
Dim aglngKigyoCd			'引継企業CD
'グローバルRequest変数定義
Dim agstrShiireFrom			'引継仕入日From
Dim agstrShiireTo			'引継仕入日To
Dim agstrKikan				'期間
Dim agintSouGokei			'集計単位  【企業単位：0 全企業：1】
Dim agintMeisai				'明細単位 【食材:0 企業:1】
Dim agintShiirekei			'仕入先優先コード 【仕入先ｺｰﾄﾞ：0  自社仕入先コード：1】
Dim agintKingkuKbn			'金額表示区分 【本部仕入金額：0  店舗仕入金額：1】
Dim agstrDaibunruiCd		'大分類CD
Dim aglngZeeKigyoCd			'FCジー企業CD
Dim agstrTenpoCd			'店舗CD
Dim agstrShiiresakiCd		'仕入先CD
Dim aglngCodeFrom			'検索条件：食材コードFrom
Dim aglngCodeTo				'検索条件：食材コードTo
Dim agstrName				'検索条件：食材名称

'グローバル変数定義
Dim agstrSystemDate			'システム日付
Dim agRecContBumon			'処理レコード件数（部門）
Dim agRecContTenpo			'処理レコード件数（店舗）
Dim agRecContKei			'処理レコード件数（合計）
Dim agRecContKigyokei		'処理レコード件数（企業合計）
Dim agRecContSoukei			'処理レコード件数（総合計）
Dim agEnableButtons
	agEnableButtons = "<script language=""javascript"">" & vbCRLF
	agEnableButtons = agEnableButtons & "<!--" & vbCRLF
	agEnableButtons = agEnableButtons & "parent.fraCommand.asEnablePreviewButton();" & vbCRLF
	agEnableButtons = agEnableButtons & "//-->" & vbCRLF
	agEnableButtons = agEnableButtons & "</script>" & vbCRLF

Dim fName
	
Dim apTaisyoKigyo()
CONST COL_KIGYO=0
CONST COL_TENPO=1
CONST COL_MAX=1
	
Dim agstrKigyoKbn				'企業区分
	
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
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'*              : 2009/03/03 Ver 9.3.3  FC対応 by 北原
'************************************************************************
Dim xIdx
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

	'引継仕入日From
	agstrShiireFrom = cfFormatDate(Request("ShiireFrom_Year"),Request("ShiireFrom_Month"),Request("ShiireFrom_Day"))				'引継仕入日To
	agstrShiireTo = cfFormatDate(Request("ShiireTo_Year"),Request("ShiireTo_Month"),Request("ShiireTo_Day"))
	'期間
	agstrKikan = Request("hidKikan")
	
	'明細単位 【食材:0 企業:1】
	If Request("rdoMeisai")="" Then
		agintMeisai = 0
	Else
		agintMeisai = Request("rdoMeisai")
	End If 
	'集計単位  【企業単位：0 全企業：1】
	if   (SESSION("PROCID") = "GSR190") then
		agintSouGokei = "0"
	elseif  SESSION("PROCID") = "GSR193" then
		agintSouGokei = "1"
	else
		if agintMeisai = "1" then
			agintSouGokei = "0"
		else
			agintSouGokei = Request("rdoGokei")
		end if
	end if
	'仕入先別集計 【仕入先ｺｰﾄﾞ：0  自社仕入先コード：1】
	agintShiirekei = Request("rdoShiirekei")
	'金額表示区分 【本部仕入金額：0  店舗仕入金額：1】
	agintKingkuKbn = CInt(Request("rdoKingakuKbn"))
	'@@@@@@@@@@@@@@@@@@@@@@@@@@ ３．DB接続
	If Not(cfConnectDatabase) Then
		Call asDisplayMsg(200)
		Exit Sub
	End If

	'FCジー企業CD
	if  (SESSION("PROCID") = "GSR190" or SESSION("PROCID") = "GSR193") then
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
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql
Dim xobjSvf					'帳票エンジン

On Error Resume Next
	
	afOpenRpt = False
	
	xSql = "SELECT * "
	'集計区分【企業単位】・明細単位【食材】の場合、
	if agintSouGokei = "0" AND agintMeisai = "0" then
		xSql = xSql & ",(RIGHT('0000000' + CONVERT(Varchar, FCジー企業CD), 8) + RIGHT('0000000' + CONVERT(Varchar, 仕入先CD), 8)) AS 改ページキー"
	else
		xSql = xSql & ",仕入先CD AS 改ページキー"
	end if
	xSql = xSql & " FROM SVS_食材別仕入表"
	xSql = xSql & " WHERE SESSIONID = '" & CStr(Session.SessionID) & "'"
	xSql = xSql & " AND 作成日時 = '" & agstrSystemDate & "'"

	'集計区分【全企業】または明細単位【企業】
	if agintSouGokei=1 or agintMeisai=1 then
		xSql = xSql & " ORDER BY 仕入先CD,BreakKey,FCジー企業CD"
	else
		xSql = xSql & " ORDER BY 出力区分,FCジー企業CD,仕入先CD,BreakKey"
	end if
	xSql = xSql & ",大分類CD,中分類CD,企業食材CD"
	'Call asHTMLDEBUGtextarea(agEnableButtons & "レポート表示", xSql, 140, 3, True)

	'SVF作成
	'★★★★ここから★★★★★	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	Set xobjSvf = New SvfAccessor
	if SESSION("PROCID") = "GSR193" then
		'帳票企業名制御の為、集計区分を企業単位とする
		agintSouGokei = "0"
	end if
	'レイアウトファイル名
	if agintMeisai = "0" then
		xobjSvf.pLayoutFileName = "gsr190_1.xml"
	else
		xobjSvf.pLayoutFileName = "gsr190_2.xml"
		'直接設定
		xobjSvf.AddItemAssign "明細単位", apMeisaiTani
	end if
	xobjSvf.AddItemAssign "集計区分", agintSouGokei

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
		Call cfSrchWriteEndLog(True, apstrSysDate)
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
%>
<script language="javascript">
<!--
	parent.fraCommand.asEnablePreviewButton();
//-->
</script>
<%
	
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()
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
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql			'SQL文
Dim xTempData		'一時値

On Error Resume Next
	
	afCreateWkData = False
	
	
	xSql = afGetInsertSql(agintSouGokei)
	'Call asHTMLDEBUGtextarea(agEnableButtons & "企業合計用明細作成", xSql, 140, 18, True)
	objConn.EXECUTE xSql,agRecContKigyokei
	If err<>0 Then
		asHTMLComment(xSql)
		Call asDisplayMsg(4)
		Call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr190")
		Exit Function
	End If
	If agRecContKigyokei=0 Then
		'asHTMLComment(xSql)
		Call asDisplayMsg(0)
		Exit Function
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
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xarrTempTenpo
	
	If InStr(Trim(CStr(Request("selTenpoList"))), "NOSELECT") <> 0 Then
		xarrTempTenpo = Request("selTenpoList")
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xarrTempTenpo, True, True, "", false) Then
			call csOutputLogTxt(err.number, "cfGetTenpoCSV(crw.asp):店舗CSV取得ｴﾗｰ", "Error","gsr190")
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
				'企業選択なし
				if aglngZeeKigyoCd = "0" then
					For xIdx = 0 To UBound(xarrTempTenpo)
						Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
						apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
						apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
					Next
				'企業選択あり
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
			
			Case "1","2","3"		'★ SVR ★
				xarrTempTenpo = Split(Trim(CStr(Request("selTenpoList"))),",")
				For xIdx = 0 To UBound(xarrTempTenpo)
					Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
					apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
					apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
				Next
		End Select
	end if
End Sub

	
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@
'@ グループ化用項目BreakKeyについてメモ                                         @
'@                                                                              @
'@  999999999.99999.99999                                                       @
'@  (企業CD).(仕入先CD)                                                         @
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
'@                                                                              @
'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@


Function afGetInsertSql(xType)
'************************************************************************
'*  関数名      : afGetInsertSql2()
'*  機能概要    : SQLの取得
'*  引数        : xType : 1:部門データ取得,2:店舗データ取得,3:合計用明細作成,4:企業合計用明細作成,4:総合計用明細作成
'*  戻り値      : INSERT用SQL
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xInsertList
Dim xSelectList
Dim xKingaku
Dim xZeigaku
Dim xKingakuKei
Dim xZeigakuKei
Dim xKigyoCd
Dim xFromTable
Dim xGroupList
Dim xTemp
	
Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM
Dim xlngJskTenpoCnt
Dim xarrJskTenpoTbl()

Dim xSqlKigyoTenpo
Dim xIdx
	
	'企業・店舗 Where句作成
	xSqlKigyoTenpo = ""
	if Session("PROCID") = "GSR190" then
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
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr190")
		Exit Function
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ INSERT対象
	xInsertList = "SESSIONID,作成日時,企業CD,BreakKey,地区CD,店舗CD,部門CD"
	xInsertList = xInsertList & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
	xInsertList = xInsertList & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分"
	xInsertList = xInsertList & ",企業CDL,企業名称L,企業名称R"
		
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ SELECT対象
	'★★★SESSIONID
	xSelectList = xSelectList & "'" & Session.SessionID & "'"
	'★★★作成日時
	xSelectList = xSelectList & ",'" & agstrSystemDate & "'"

	'★★★企業CD
	xSelectList = xSelectList & "," & aglngKigyoCd 
	
	'★★★BreakKey
	xSelectList = xSelectList & ",RIGHT('0000' + CONVERT(VARCHAR,M_企業食材.大分類CD),4)+RIGHT('             ' + S_仕入日次実績F.企業食材CD,13)+M_大分類.大分類名称+M_企業食材.企業食材名称"

	Select Case xType
	Case 0	'企業合計用明細作成
		xSelectList = xSelectList & ",99999"	'地区CD
		xSelectList = xSelectList & ",99999"	'店舗CD
		xSelectList = xSelectList & ",99999"	'部門CD
	Case 1	'総合計用明細作成
		xSelectList = xSelectList & ",99999"	'地区CD
		xSelectList = xSelectList & ",99999"	'店舗CD
		xSelectList = xSelectList & ",99999"	'部門CD
	End Select
		
	'★★★大分類CD,大分類名,中分類CD,企業食材CD,食材名
	xSelectList = xSelectList & ",M_企業食材.大分類CD"
	xSelectList = xSelectList & ",M_大分類.大分類名称"
	xSelectList = xSelectList & ",0"
	xSelectList = xSelectList & ",S_仕入日次実績F.企業食材CD"
	xSelectList = xSelectList & ",M_企業食材.企業食材名称"
	
	'★★★仕入数量,合計金額
	xSelectList = xSelectList & ",SUM(S_仕入日次実績F.仕入実績数量)"
	If agintKingkuKbn = 0 Then
		'本部金額使用
		xSelectList = xSelectList & ",SUM(S_仕入日次実績F.仕入実績金額)"
	Else
		'店舗金額使用
		xSelectList = xSelectList & ",SUM(S_仕入日次実績F.店舗仕入実績金額)"
	End If
	
	'★★★仕入先CD,ASPIT仕入先CD,仕入先名
	Select Case agintShiirekei
	Case 0	'有
		xSelectList = xSelectList & ",RIGHT('        ' + CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD),8)"
	Case 1	'有（自社仕入先コード）
		xSelectList = xSelectList & ",RIGHT('        ' + CASE M_企業仕入先.自社仕入先CD WHEN '' THEN CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD)"
		xSelectList = xSelectList & " ELSE ISNULL(M_企業仕入先.自社仕入先CD,CONVERT(varchar,S_仕入日次実績F.仕入先CD)) END,8)"
	End Select
	xSelectList = xSelectList & ",S_仕入日次実績F.仕入先CD,M_企業仕入先.仕入先略称"
	
	'★★★FCジー企業CD,FCジー企業名称
	if  SESSION("PROCID") = "GSR193" then
		xSelectList = xSelectList & ",999999999,''"
	ElseIf xType = 1 Then	'総合計用明細作成
		xSelectList = xSelectList & ",999999999,'" & STR_SOUGOUKEI & "'"
	Else	
		xSelectList = xSelectList & ",S_仕入日次実績F.企業CD"
		xSelectList = xSelectList & ",WK_FCザー.企業略称"
	End If
	
	'★★★期間
	xSelectList = xSelectList & ",'" & agstrKikan & "'"
	
	'★★★出力区分
	if xType=0 then
		xSelectList = xSelectList & ",CASE S_仕入日次実績F.企業CD WHEN " & aglngKigyoCd & " THEN '0' ELSE '1' END"
	else
		xSelectList = xSelectList & ",'0'"
	end if

	xSelectList = xSelectList & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
	xSelectList = xSelectList & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
	'集計区分【全企業】時、企業Ｒを出力しない
	if  agintSouGokei = "1"  then
		xSelectList = xSelectList & ", '' AS 企業表示R"
	else
		xSelectList = xSelectList & ", " & xstrItemKigyoDisp_R & " AS 企業表示R"
	end if
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ FROM対象
	If aglngZeeKigyoCd <> "0" Then
		If aglngZeeKigyoCd = "" or Trim(aglngZeeKigyoCd) = Trim(aglngKigyoCd) Then
			'企業指定：自企業
			xKigyoCd = aglngKigyoCd
		Else
			'企業指定：FCジー企業
			xKigyoCd = aglngZeeKigyoCd
		End If
	end if
	xFromTable = "(SELECT * FROM S_仕入日次実績F"
	xFromTable = xFromTable & xSqlKigyoTenpo
	xFromTable = xFromTable & " AND 仕入日 BETWEEN '" & agstrShiireFrom & "' AND '" & agstrShiireTo & "'"
	if agstrShiiresakiCd <> "" then
		xFromTable = xFromTable & " AND S_仕入日次実績F.仕入先CD IN (" & agstrShiiresakiCd & ")"
	end if
	xFromTable = xFromTable & ") AS S_仕入日次実績F"
	xFromTable = xFromTable & " INNER JOIN"
	xFromTable = xFromTable & " (SELECT * FROM M_企業食材"
	xTemp = "WHERE"
	If aglngZeeKigyoCd <> "0" Then
		xFromTable = xFromTable & " " & xTemp & " 企業CD=" & xKigyoCd
		xTemp = "AND"
	End If
	If agstrDaibunruiCd <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 大分類CD IN (" & agstrDaibunruiCd & ")"
		xTemp = "AND"
	End If
	If aglngCodeFrom <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材CD >= '" & aglngCodeFrom & "'"
		xTemp = "AND"
	End If
	If aglngCodeTo <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材CD <= '" & aglngCodeTo & "'"
		xTemp = "AND"
	End If
	If agstrName <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材名称 LIKE '%" & agstrName & "%'"
		xTemp = "AND"
	End If
	xFromTable = xFromTable & ") M_企業食材"
	xFromTable = xFromTable & " ON M_企業食材.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_企業食材.企業食材CD=S_仕入日次実績F.企業食材CD"
	xFromTable = xFromTable & " LEFT JOIN M_大分類"
	xFromTable = xFromTable & " ON M_大分類.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_大分類.大分類CD=M_企業食材.大分類CD"
	xFromTable = xFromTable & " INNER JOIN M_企業仕入先"
	xFromTable = xFromTable & " ON M_企業仕入先.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_企業仕入先.仕入先CD=S_仕入日次実績F.仕入先CD"
	xFromTable = xFromTable & " LEFT JOIN M_企業 WK_FCザー"
	xFromTable = xFromTable & " ON S_仕入日次実績F.企業CD=WK_FCザー.企業CD"
	xFromTable = xFromTable & xstrJoinSql
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ GROUP BY対象
	if SESSION("PROCID") = "GSR193" then
		xGroupList = "M_企業食材.大分類CD,M_大分類.大分類名称"
	else
		Select Case xType
		Case 1	'総合計用明細作成
			xGroupList = "M_企業食材.大分類CD,M_大分類.大分類名称"
		Case else	'企業合計用明細作成
			xGroupList = "S_仕入日次実績F.企業CD,M_企業食材.大分類CD,M_大分類.大分類名称,WK_FCザー.企業略称"
		End Select
	end if
	if agintShiirekei=1 then
		xGroupList = xGroupList & ",M_企業仕入先.自社仕入先CD"
	end if
	xGroupList = xGroupList & ",S_仕入日次実績F.企業食材CD,M_企業食材.企業食材名称"
	xGroupList = xGroupList & ",S_仕入日次実績F.仕入先CD,M_企業仕入先.仕入先略称"

	if xstrItemKigyoCD_L <> "NULL" then
		xGroupList = xGroupList & ", " & xstrItemKigyoCD_L
	end if
	if xstrItemKigyoNM_L <> "NULL" then
		xGroupList = xGroupList & ", " & xstrItemKigyoNM_L
	end if
	if xstrItemKigyoDisp_R <> "NULL" and not(agintSouGokei = "1") then
		xGroupList = xGroupList & ", " & xstrItemKigyoDisp_R
	end if		
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ 組み立て
	afGetInsertSql = "INSERT INTO SVS_食材別仕入表 (" & xInsertList & ") " _
					& "SELECT " & xSelectList _
					& " FROM " & xFromTable _
					& " GROUP BY " & xGroupList
End Function


Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : asDisplayMsg()
'*  版数        : 001
'*  機能概要    : メッセージ表示HTML文作成
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg

'☆☆☆　Satus表示　☆☆☆☆
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆

	Select Case apintMsgCd
	Case 0
		apstrMsg = "検索データはありませんでした"
	Case 1,2,3,4,5
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	Case 200
		apstrMsg = "データベース接続エラー<br>(管理者に問い合わせてください)"
	End Select
	
%>
<body onload="parent.fraCommand.asEnablePreviewButton();">
	<table WIDTH="100%" HEIGHT="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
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

