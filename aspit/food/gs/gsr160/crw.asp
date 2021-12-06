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
Response.Buffer = TRUE 

Const STR_KIGYOKEI = "企業合計"
Const STR_SOUGOUKEI = "総 合 計"
'Dim rptServer
Dim fName
Dim bRunSuccess
'Dim bHeaderAdded
Dim iWhichRpt
Dim xSql				'SQL文
Dim xCnt
Dim xFlg				'店舗区分【店舗：4  本部：3】
Dim apShiireFrom		'引継仕入日From
Dim apShiireTo			'引継仕入日To
Dim apShiireHyojiFrom	'引継仕入日From(表示用)
Dim apShiireHyojiTo		'引継仕入日To(表示用)
Dim apMeisaiTani		'明細単位 【0:食材, 1:店舗, 2:部門, 3:仕入先, 4:自社仕入先, 5:企業】
Dim apShukeiKubn		'集計区分【0:企業単位, 1:総合計】
Dim apKingakuHyojiKubn	'金額表示区分【0:本部仕入金額, 1:店舗仕入金額】
Dim apZeeKigyoCd		'ｼﾞｰ企業CD
Dim apDaibunruiCd		'選択大分類CD
Dim apTenpoCd			'店舗CD
Dim apShiireSakiCd		'仕入先CD
Dim apSyokuzaiFrom		'食材CD_From	
Dim apSyokuzaiTo		'食材CD_To
Dim apSyokuzaiNm		'食材名称
Dim apstrSysDate		'作成日時セット

Dim apTaisyoKigyo()
CONST COL_KIGYO=0
CONST COL_TENPO=1
CONST COL_MAX=1

'************************************************************************
'*  ファイル名  : crw.asp
'*  機能概要    : 明細画面を表示
'*  備考        :
'*  更新履歴    : 2003/09/19 Ver 001 版数を001とする  by 山村
'*              : 2008/03/03 Rev 8.3.3 大分類を選択してプレビュー実施した場合に内部並列処理でデッドロックが発生する不具合を修正 by 安倍
'*              : 2009/03/05 Rev 9.3.5 エラーログ追加,gsr162時のバグ修正　by 大庭
'*              : 2010/03/26 Rev 10.3.26 FCｼﾞｰ機能追加、SVR対応、帳票SVF化　by 田中
'*              : Rev 21.12.3  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No32 by 吉村
'************************************************************************
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.removeAttribute("disabled");
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}

//-->
</script>
</head>

<%
Dim agstrSessionID			'SESSIONID
Dim agstrSystemDate			'システム日付
Dim aglngKigyoCd			'引継企業CD
Dim agstrTenpoCd				'店舗CD
Dim agstrKigyoKbn				'企業区分
	
	'メイン
	call asMain
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'作成日時セット
	apstrSysDate = cfSetDatetime()
	
'☆☆☆　Satus表示　☆☆☆☆
	apcntStatus=20
	call csSetPGSTATUS_H()
'☆☆☆　Satus表示　☆☆☆☆
	
	'帳票作成処理開始ﾒｯｾｰｼﾞ制御関数
	'call csClrRPTSTATUS()
	'帳票作成処理開始ﾒｯｾｰｼﾞ表示
	'call csSetRPTSTATUS()

	'レポート表示
	call asOpenRpt

end sub
%>
<%
Sub asOpenRpt()
'************************************************************************
'*  関数名　　: Sub asOpenRpt() 
'*  版数　　　: 001
'*  機能概要　: レポート表示
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	 : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apobjCommand	'ｺﾏﾝﾄﾞ
'Dim xCnt
Dim apTempCnt
Dim apTempData()
Dim xTenpo	
Dim xobjSvf					'帳票エンジン
	
	on error resume next

	'データベース接続
	call cfConnectDatabase

	agstrSessionID = session.SessionID	'SESSIONID
	aglngKigyoCd =Session("WK_ComCD")	'引継企業CD
	xFlg = SESSION("WK_ComType")		'店舗区分【店舗：4  本部：3】
	agstrSystemDate = cfSetDatetime()	'システム日付	
	agstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	agstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	'引継仕入日From	
	apShiireHyojiFrom = cfFormatDate(Request("ShiireFrom_Year"),Request("ShiireFrom_Month"),Request("ShiireFrom_Day"))				
	apShiireFrom = Request("ShiireFrom_Year") & "/" & Request("ShiireFrom_Month") & "/" & Request("ShiireFrom_Day")
'	apShiireHyojiFrom = Request("ShiireFrom_Year") & "年" & Request("ShiireFrom_Month") & "月" & Request("ShiireFrom_Day") & "日(" & Request("YoubiFrom") & ")"	

	'引継仕入日To
	apShiireHyojiTo = cfFormatDate(Request("ShiireTo_Year"),Request("ShiireTo_Month"),Request("ShiireTo_Day"))
	apShiireTo = Request("ShiireTo_Year") & "/" & Request("ShiireTo_Month") & "/" & Request("ShiireTo_Day")
'	apShiireHyojiTo = Request("ShiireTo_Year") & "年" & Request("ShiireTo_Month") & "月" & Request("ShiireTo_Day") & "日(" & Request("YoubiTo") & ")"
	apMeisaiTani = Request("radMeisai")		'明細単位 【0:食材, 1:店舗, 2:部門, 3:仕入先, 4:自社仕入先, 5:企業】	
	if   (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") then
		apShukeiKubn = "0"
	else
		if apMeisaiTani = "5" then
			apShukeiKubn = "0"
		else
			apShukeiKubn	= Request("radShukeiKubn")	'集計区分
		end if
	end if
	
	apKingakuHyojiKubn	= Request("radKingakuHyojiKubn")	'金額表示区分

	if apMeisaiTani="" then apMeisaiTani = "0"

	'ｼﾞｰ企業CD
	if request("selKigyo") = "NOSELECT" or request("selKigyo") = "-1" then
		apZeeKigyoCd = 0
	elseif  (SESSION("PROCID") = "GSR160" or SESSION("PROCID") = "GSR163") then
		apZeeKigyoCd = 0
	else
		apZeeKigyoCd = request("selKigyo")
	end if

	call asSetOutputKigyoTenpo()

	'大分類CD
	if request("selDaibunruiList")(1) = "NOSELECT" then
		apDaibunruiCd = 0
	else
		apDaibunruiCd = replace(request("selDaibunruiList")," ","")
	end if
	
	'仕入先CD
	if request("selShiireSakiNm")(1) = "NOSELECT" then
		apShiireSakiCd = 0
	else
		apShiireSakiCd = replace(request("selShiireSakiNm")," ","")
	end if

	apSyokuzaiFrom = Request("txtSyokuzaiCdF")	'食材CD_From	
	apSyokuzaiTo = Request("txtSyokuzaiCdT")	'食材CD_To
	apSyokuzaiNm = Request("txtSyokuzaiNm")		'食材名称	

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,agstrSystemDate)
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	If Not(afCreateWkData) Then'ワーク作成
		If PG_KANSHI="ON" Then
			Call cfSrchWriteEndLog(False,agstrSystemDate)
		End If
		Call cfCloseDatabase
		Exit Sub
	End If
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(3)
'☆☆☆　Satus表示　☆☆☆☆
			
	if err<>0 then
		call asErrorHTML(1)
		exit sub
	end if
			
	if xCnt=0 then
		call asErrorHTML(0)
		exit sub
	end if

   'SVF作成
    '★★★★ここから★★★★★
	Call csSetPGSTATUS_Bar(5)

    xSql  = " SELECT * "
	if  apShukeiKubn = "0" and (SESSION("PROCID") = "GSR161" or SESSION("PROCID") = "GSR162") and apMeisaiTani <> "5" then
		xSql = xSql & ",FCジー企業名称 AS 改ページキー"
	else
		xSql = xSql & ",'' AS 改ページキー"
	end if
		
    xSql  = xSql & " FROM SVS_食材別仕入表"

    xSql = xSql & " WHERE SESSIONID='" & agstrSessionID & "' AND 作成日時='" & agstrSystemDate & "'"
    
    select case apMeisaiTani
		case 0,1,2
			xSql = xSql & " ORDER BY FCジー企業CD,大分類CD,大分類名,企業食材CD,食材名,部門CD,部門名,店舗CD,店舗名"
		case 3,4
			xSql = xSql & " ORDER BY FCジー企業CD,大分類CD,大分類名,企業食材CD,食材名,仕入先CD,仕入先名"
		case 5
			xSql = xSql & " ORDER BY 大分類CD,大分類名,企業食材CD,食材名,FCジー企業CD"
	end select
	
	' 対象データがあるか調べる
	Select Case cfMkArraySearchData(xSql , apTempCnt, apTempData, false)
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Call asDataNoneHTML()
			Exit Sub
		Case SQL_NG
			call csOutputLogTxt(err.number, "asOpenRpt(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
			Call asErrorHTML(0)
			Exit Sub
	End Select

	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
    if apMeisaiTani = "0" then
		xobjSvf.pLayoutFileName = "gsr160_1.xml"
	else
		xobjSvf.pLayoutFileName = "gsr160_2.xml"
		'直接設定
		xobjSvf.AddItemAssign "明細単位", apMeisaiTani
	end if	

	xobjSvf.AddItemAssign "集計区分", apShukeiKubn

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

	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

%>
<script language="JavaScript">
<!--//
	ajPrevOn();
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

'    '★★★★ここまで★★★★★

	'DB接続解除
	call cfCloseDatabase
	
end sub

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
	
'対象の企業CDを抽出

	
	xSql = afGetInsertSql(apShukeiKubn)

	'Call asHTMLDEBUGtextarea(agEnableButtons & "企業合計用明細作成", xSql, 140, 18, True)
	objConn.EXECUTE xSql,xCnt
	If err<>0 Then
		'asHTMLComment(xSql)
		call csOutputLogTxt(err.number, "afCreateWkData(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gsr160")
		Call asErrorHTML(1)
		Exit Function
	End If
	If xCnt=0 Then
		'asHTMLComment(xSql)
		Call asErrorHTML(0)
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
'*  更新履歴　: 2010/03/26 Ver 001 版数を001とする by 田中
'************************************************************************
	Dim xIdx
	Dim xJdx
	Dim xarrTempTenpo

	If InStr(Trim(CStr(Request("selTenpoList"))), "NOSELECT") <> 0 Then
		xarrTempTenpo = Request("selTenpoList")	
			
		If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), "", Right(Session("PROCID"),1), xarrTempTenpo, True, True, "", False) Then
			call csOutputLogTxt(err.number, "asSetOutputKigyoTenpo(crw.asp):店舗CSV取得ｴﾗｰ", "Error","gsr160")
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
				if apZeeKigyoCd = "0" then
					For xIdx = 0 To UBound(xarrTempTenpo)
						Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
						apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
						apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
					Next
				else
					xJdx = 0
					For xIdx = 0 To UBound(xarrTempTenpo)

						if Clng(apZeeKigyoCd) = Clng(left(trim(xarrTempTenpo(xIdx)),8)) then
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
'*  関数名      : afGetInsertSql2()
'*  機能概要    : SQLの取得
'*  引数        : xType : 1:部門データ取得,2:店舗データ取得,3:合計用明細作成,4:企業合計用明細作成,4:総合計用明細作成
'*  戻り値      : INSERT用SQL
'*  更新履歴    : 2006/09/28 Ver 001 版数を001とする  by 山村
'*  更新履歴    : 2009/03/05 Rev 9.3.5 gsr162時のバグ修正(店舗選択なし時､紐付きのない店舗が表示される) by 大庭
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

On Error Resume Next

	'企業・店舗 Where句作成
	xSqlKigyoTenpo = ""
	if Session("PROCID") = "GSR160" then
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
						, xstrItemTenpoNM, False) Then
		'エラー
		agintError = 99
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gsr160")
		Exit Function
	End If

	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ INSERT対象
	xInsertList = "SESSIONID,作成日時,企業CD,地区CD,店舗CD,店舗名,部門CD,部門名"
	xInsertList = xInsertList & ",大分類CD,大分類名,中分類CD,企業食材CD,食材名,仕入数量,合計金額"
	xInsertList = xInsertList & ",仕入先CD,ASPIT仕入先CD,仕入先名,FCジー企業CD,FCジー企業名称,期間,出力区分,出力区分2"
	xInsertList = xInsertList & ",企業CDL,企業名称L,企業名称R"

	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ SELECT対象
	'SESSIONID
	xSelectList = xSelectList & "'" & Session.SessionID & "' AS SESSIONID"
	'作成日時
	xSelectList = xSelectList & ",'" & agstrSystemDate & "' AS 作成日時"
	
	'企業CD
	if apShukeiKubn=0 then'0:企業単位　1:総合計
		xSelectList = xSelectList & "," & aglngKigyoCd & " AS 企業CD"
	else
		xSelectList = xSelectList & ",0 AS 企業CD"
	end if
	
	'地区CD 
	xSelectList = xSelectList & ",99999 AS 地区CD"

    If apMeisaiTani <> 1 AND apMeisaiTani <> 2 Then '明細単位(店舗, 部門)
		'店舗CD
       xSelectList = xSelectList & ",0 as 店舗CD"
        '店舗名称
        xSelectList = xSelectList & ",'' as 店舗名"
    Else
        xSelectList = xSelectList & ",S_仕入日次実績F.店舗CD"
        xSelectList = xSelectList & ",M_店舗.店舗名称"
    End If

    If apMeisaiTani = 2 Then '明細単位(部門)
		'部門CD
        xSelectList = xSelectList & ",ISNULL(S_仕入日次実績F.部門CD, 0)"
        '部門名称
        xSelectList = xSelectList & ",ISNULL(M_部門.部門名称, '')"
    Else
        xSelectList = xSelectList & ",0 as 部門CD"
        xSelectList = xSelectList & ",'' as 部門名"
    End If
    
	'大分類CD
	xSelectList = xSelectList & ",M_企業食材.大分類CD AS 大分類CD"
	'大分類名
	xSelectList = xSelectList & ",M_大分類.大分類名称 AS 大分類名"
	'中分類CD
	xSelectList = xSelectList & ",0 AS 中分類CD"	
	'企業食材CD
	xSelectList = xSelectList & ",S_仕入日次実績F.企業食材CD AS 企業食材CD"
	'食材名
	xSelectList = xSelectList & ",M_企業食材.企業食材名称 AS 食材名"
	'仕入数量
	xSelectList = xSelectList & ",SUM(S_仕入日次実績F.仕入実績数量) AS 仕入数量"
	
	'合計金額
	If apKingakuHyojiKubn = "0" Then
		'金額表示区分(本部)
		xSelectList = xSelectList & ",SUM(S_仕入日次実績F.仕入実績金額) AS 合計金額"
	Else
		'金額表示区分(店舗)
		xSelectList = xSelectList & ",SUM(S_仕入日次実績F.店舗仕入実績金額) AS 合計金額"
	End If
				
	'★★★仕入先CD,ASPIT仕入先CD,仕入先名
	Select Case apMeisaiTani
		Case "3"	'仕入先コード
			xSelectList = xSelectList & " ,RIGHT('        ' + CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD),8) AS 仕入先CD"
			xSelectList = xSelectList & ",S_仕入日次実績F.仕入先CD AS ASPIT仕入先CD"
			xSelectList = xSelectList & ",M_企業仕入先.仕入先略称 AS 仕入先名"

		Case "4"	'自社仕入先コード
			xSelectList = xSelectList & " ,RIGHT('        ' + CASE M_企業仕入先.自社仕入先CD WHEN '' THEN CONVERT(VARCHAR,S_仕入日次実績F.仕入先CD)"
			xSelectList = xSelectList & " ELSE ISNULL(M_企業仕入先.自社仕入先CD,CONVERT(varchar,S_仕入日次実績F.仕入先CD)) END,8) AS 仕入先CD"
			xSelectList = xSelectList & ",S_仕入日次実績F.仕入先CD AS ASPIT仕入先CD"
			xSelectList = xSelectList & ",M_企業仕入先.仕入先略称 AS 仕入先名"
		Case else
			xSelectList = xSelectList & " ,99999 AS 仕入先CD"
			xSelectList = xSelectList & " ,99999 AS ASPIT仕入先CD"
			xSelectList = xSelectList & " ,'' AS 仕入先名"
	End Select
	
	'★★★FCジー企業CD,FCジー企業名称
	If xType = 1 Then	'総合計用明細作成
			xSelectList = xSelectList & ",999999999 AS FCジー企業CD,'" & STR_SOUGOUKEI & "' AS FCジー企業名称"
	Else
		if xFlg = "3" then
			xSelectList = xSelectList & ",S_仕入日次実績F.企業CD AS FCジー企業CD"
			xSelectList = xSelectList & ",WK_FCザー.企業略称 AS FCジー企業名称"
		else
			xSelectList = xSelectList & ",'0' AS FCジー企業CD"
			xSelectList = xSelectList & ",'' AS FCジー企業名称"					
		end if
		If apZeeKigyoCd = "" or Trim(apZeeKigyoCd) = Trim(aglngKigyoCd) Then
			'企業指定：自企業
			xKigyoCd = aglngKigyoCd
		Else
			'企業指定：FCジー企業
			xKigyoCd = apZeeKigyoCd
		End If
	End If
	
	'期間
	xSelectList = xSelectList & ",'" &Request("hidKikan") & "' AS 期間"
	
	'出力区分
	if apShukeiKubn=0 then
		xSelectList = xSelectList & ",'1' AS 出力区分"'企業単位
	else
		xSelectList = xSelectList & ",'0' AS 出力区分"'総合計
	end if
	
	xSelectList = xSelectList & ",'" & apMeisaiTani & "' AS 出力区分2"

	if apShukeiKubn=0 then'0:企業単位　1:総合計
		xSelectList = xSelectList & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSelectList = xSelectList & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSelectList = xSelectList & ", " & xstrItemKigyoDisp_R & " AS 企業表示R"
	else
		xSelectList = xSelectList & ", " & xstrItemKigyoCD_L   & " AS 企業CDL"
		xSelectList = xSelectList & ", " & xstrItemKigyoNM_L   & " AS 企業名称L"
		xSelectList = xSelectList & ", '' AS 企業表示R"
	end if
	
	
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ FROM対象
'	If apZeeKigyoCd = "0" Then
'		'企業指定：選択なし（自企業＆FCジー企業）
'		xFromTable = "(SELECT S_仕入日次実績F.* FROM S_仕入日次実績F"
'		xFromTable = xFromTable & " INNER JOIN M_店舗"
'		xFromTable = xFromTable & " ON M_店舗.企業CD=S_仕入日次実績F.企業CD"
'		xFromTable = xFromTable & " AND M_店舗.店舗CD=S_仕入日次実績F.店舗CD"
'		xFromTable = xFromTable & " WHERE S_仕入日次実績F.仕入日 BETWEEN '" & apShiireHyojiFrom & "' AND '" & apShiireHyojiTo & "'"
'		if SESSION("PROCID") = "GSR162" then
'			xFromTable = xFromTable & " AND (M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd & " OR M_店舗.企業CD=" & aglngKigyoCd & ")"
'		elseif SESSION("PROCID") = "GSR161" then		
'			xFromTable = xFromTable & " AND (M_店舗.FCｵｰﾅｰ企業CD=" & aglngKigyoCd & " OR M_店舗.企業CD=" & aglngKigyoCd & ")"
'		end if
'		if apShiireSakiCd <> "0" then
'			xFromTable = xFromTable & " AND S_仕入日次実績F.仕入先CD IN (" & apShiireSakiCd & ")"
'		end if
'		xFromTable = xFromTable & ") S_仕入日次実績F"
'	Else
		xFromTable = "(SELECT S_仕入日次実績F.* FROM S_仕入日次実績F"
		xFromTable = xFromTable & xSqlKigyoTenpo
		xFromTable = xFromTable & " AND 仕入日 BETWEEN '" & apShiireHyojiFrom & "' AND '" & apShiireHyojiTo & "'"
		
		if apShiireSakiCd <> "0" then
			xFromTable = xFromTable & " AND S_仕入日次実績F.仕入先CD IN (" & apShiireSakiCd & ")"
		end if
		xFromTable = xFromTable & ") AS S_仕入日次実績F"
'	End If
	xFromTable = xFromTable & " INNER JOIN"
	xFromTable = xFromTable & " (SELECT * FROM M_企業食材"
	xTemp = "WHERE"
	If apZeeKigyoCd <> "0" Then
		xFromTable = xFromTable & " " & xTemp & " 企業CD=" & xKigyoCd
		xTemp = "AND"
	End If
	If apDaibunruiCd <> "0" Then
		xFromTable = xFromTable & " " & xTemp & " 大分類CD IN (" & apDaibunruiCd & ")"
		xTemp = "AND"
	End If
	If apSyokuzaiFrom <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材CD >= '" & apSyokuzaiFrom & "'"
		xTemp = "AND"
	End If
	If apSyokuzaiTo <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材CD <= '" & apSyokuzaiTo & "'"
		xTemp = "AND"
	End If
	If apSyokuzaiNm <> "" Then
		xFromTable = xFromTable & " " & xTemp & " 企業食材名称 LIKE '%" & apSyokuzaiNm & "%'"
		xTemp = "AND"
	End If
	xFromTable = xFromTable & ") M_企業食材"
	xFromTable = xFromTable & " ON M_企業食材.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_企業食材.企業食材CD=S_仕入日次実績F.企業食材CD"
'' chg-sta 2008/03/03
''	xFromTable = xFromTable & " LEFT JOIN M_大分類"
''	xFromTable = xFromTable & " ON M_大分類.企業CD=S_仕入日次実績F.企業CD"
''	xFromTable = xFromTable & " AND M_大分類.大分類CD=M_企業食材.大分類CD"
''	xFromTable = xFromTable & " INNER JOIN M_企業仕入先"
''	xFromTable = xFromTable & " ON M_企業仕入先.企業CD=S_仕入日次実績F.企業CD"
''	xFromTable = xFromTable & " AND M_企業仕入先.仕入先CD=S_仕入日次実績F.仕入先CD"
''	if xFlg = "3" then
''		xFromTable = xFromTable & " LEFT JOIN M_企業 WK_FCザー"
''		xFromTable = xFromTable & " ON S_仕入日次実績F.企業CD=WK_FCザー.企業CD"
''	end if
''	xFromTable = xFromTable & " LEFT JOIN M_店舗"
''	xFromTable = xFromTable & " ON M_店舗.企業CD=S_仕入日次実績F.企業CD"
''	xFromTable = xFromTable & " AND M_店舗.店舗CD=S_仕入日次実績F.店舗CD"
''	xFromTable = xFromTable & " LEFT JOIN M_部門"
''	xFromTable = xFromTable & " ON M_部門.企業CD=S_仕入日次実績F.企業CD"
''	xFromTable = xFromTable & " AND M_部門.部門CD=S_仕入日次実績F.部門CD"
''	xFromTable = xFromTable & " AND M_部門.店舗CD=S_仕入日次実績F.店舗CD"
	xFromTable = xFromTable & " inner JOIN M_大分類"
	xFromTable = xFromTable & " ON M_大分類.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_大分類.大分類CD=M_企業食材.大分類CD"
	xFromTable = xFromTable & " inner JOIN M_企業仕入先"
	xFromTable = xFromTable & " ON M_企業仕入先.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_企業仕入先.仕入先CD=S_仕入日次実績F.仕入先CD"
	if xFlg = "3" then
		xFromTable = xFromTable & " inner JOIN M_企業 WK_FCザー"
		xFromTable = xFromTable & " ON S_仕入日次実績F.企業CD=WK_FCザー.企業CD"
	end if
	xFromTable = xFromTable & " inner JOIN M_店舗"
	xFromTable = xFromTable & " ON M_店舗.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_店舗.店舗CD=S_仕入日次実績F.店舗CD"
	xFromTable = xFromTable & " left JOIN M_部門"
	xFromTable = xFromTable & " ON M_部門.企業CD=S_仕入日次実績F.企業CD"
	xFromTable = xFromTable & " AND M_部門.部門CD=S_仕入日次実績F.部門CD"
	xFromTable = xFromTable & " AND M_部門.店舗CD=S_仕入日次実績F.店舗CD"
	xFromTable = xFromTable & xstrJoinSql
'' chg-end 2008/03/03
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ GROUP BY対象
	if SESSION("PROCID") = "GSR163" then
		xGroupList = "M_企業食材.大分類CD,M_大分類.大分類名称"		
	else
		Select Case xType
		Case 1	
			'総合計
			xGroupList = "M_企業食材.大分類CD,M_大分類.大分類名称"		
		Case else	
			'企業単位
			xGroupList = "S_仕入日次実績F.企業CD,M_企業食材.大分類CD,M_大分類.大分類名称"
			if xFlg = "3" then
				xGroupList = xGroupList & ",WK_FCザー.企業略称"
			end if	
		End Select
	end if
	if apMeisaiTani="3" or apMeisaiTani="4" then
		xGroupList = xGroupList & ",S_仕入日次実績F.仕入先CD,M_企業仕入先.仕入先略称"
	end if
	
	if apMeisaiTani="4" then
		xGroupList = xGroupList & ",M_企業仕入先.自社仕入先CD,M_企業仕入先.仕入先略称"
	end if

	xGroupList = xGroupList & ",S_仕入日次実績F.企業食材CD,M_企業食材.企業食材名称"

    If apMeisaiTani = "1" OR apMeisaiTani = 2 Then '明細単位(店舗, 部門)
			xGroupList = xGroupList & ",S_仕入日次実績F.店舗CD"
			xGroupList = xGroupList & ",M_店舗.店舗名称"
    End If	
	
    If apMeisaiTani = "2" Then '明細単位(店舗, 部門)
			xGroupList = xGroupList & ",ISNULL(S_仕入日次実績F.部門CD, 0)"
			xGroupList = xGroupList & ",ISNULL(M_部門.部門名称, '')"
    End If
    
	if xstrItemKigyoCD_L <> "NULL" then
		xGroupList = xGroupList & ", " & xstrItemKigyoCD_L
	end if
	if xstrItemKigyoNM_L <> "NULL" then
		xGroupList = xGroupList & ", " & xstrItemKigyoNM_L
	end if
	if apShukeiKubn=0 then'0:企業単位　1:総合計
		if xstrItemKigyoDisp_R <> "NULL" then
			xGroupList = xGroupList & ", " & xstrItemKigyoDisp_R
		end if		
	end if
	'@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@@ 組み立て
	afGetInsertSql = "INSERT INTO SVS_食材別仕入表 (" & xInsertList & ") " _
					& "SELECT " & xSelectList _
					& " FROM " & xFromTable _
					& " GROUP BY " & xGroupList
End Function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML(apintError) 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError :エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴	 : 2003/09/19 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	Dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "検索データはありませんでした"
			'操作監視履歴(検索終了)
			if PG_KANSHI="ON" then
				call cfSrchWriteEndLog(false,agstrSystemDate)
			end if
		case 1
			apstrMsg = "データベースエラー（管理者に確認してください）"
			
	end select
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
	<!--<body onload="setTimeout('csClrRPTSTATUS()',3000)">-->
	<body onload="ajPrevOn();">
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = apstrMsg %><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
	
<%
end sub
%>

