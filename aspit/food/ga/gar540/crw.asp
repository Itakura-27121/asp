<%@ Language=VBScript %>
<% option explicit%>
<%
Response.Buffer = TRUE 

Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*	ファイル名	: crw.asp
'*	機能概要	: レポート表示
'*	備考		:
'*	更新履歴	: 2004/10/29 Ver 001 版数を001とする  by 山村
'*				: Rev 12.6.29  帳票データの閉店店舗対応 by 吉村
'*				: Rev 12.7.9   閉店店舗基準日を対象期間From-1年→対象期間Fromに変更 by 田坂
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script language="javascript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajPrevOn(){
	parent.fraCommand.imgPreview.disabled=false;
	parent.fraCommand.imgPreview.src="../images/preview.gif";
}

//-->
</script>
<%
Dim aplngKigyoCd				'所属企業CD
Dim apstrKigyoKbn				'企業区分
Dim apstrTenpoCd				'店舗CD
Dim apstrDateF					'対象日FROM
Dim apstrDateT					'対象日TO
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日付
Dim apstrPrcID					'GAR540;通常 GAR543;SVR

Dim apTaisyoKigyo()
Dim apHeitenList()
CONST COL_KIGYO=0
CONST COL_TENPO=1
CONST COL_MAX=1

	call asMain

Sub asMain()
'************************************************************************
'*	関数名		: Sub asMain() 
'*	機能概要	: ﾒｲﾝ処理
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************

	'ｾｯｼｮﾝﾁｪｯｸ
	if not cfSessionChk then exit sub
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_H()
	apcntStatus = 20
'☆☆☆　Satus表示　☆☆☆☆

	'DB接続
	if Not(cfConnectDatabase) then
		call asErrorHTML(99)
		exit sub
	end if

	aplngKigyoCd = Session("wk_ComCD")
	apstrTenpoCd		= Trim(CStr(Session("wk_BrcCD")))				'店舗CD
	apstrKigyoKbn       = Trim(CStr(Session("wk_ComType")))				'企業区分
	apstrSessionID = Session.SessionID
	apstrSysDate = Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss")
	apstrPrcID     = Session("PROCID")			'GAR540;通常 GAR543;SVR
	
	call asSetOutputKigyoTenpo()

	'操作監視履歴(検索開始)
	if PG_KANSHI="ON" then
		call cfSrchWriteLog(false,apstrSysDate)
	end if
	
	'対象日FROM
	apstrDateF = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month") & "/" & Request("TaisyoFrom_Day")
	'対象日TO
	apstrDateT = Request("TaisyoTo_Year") & "/" & Request("TaisyoTo_Month") & "/" & Request("TaisyoTo_Day")

	'ﾃﾞｰﾀ取得
	if Not(afGetData()) then exit sub
	'帳票出力		
	call afOpenRpt()
	
end sub


Sub asSetOutputKigyoTenpo()
'************************************************************************
'*	関数名		: Sub asSetOutputKigyoTenpo() 
'*	機能概要	: 出力対象企業/店舗の設定
'*	引数		: 無し
'*	備考		:
'*	更新履歴	: 2010/03/16 Ver 001 版数を001とする by 田中
'*				: Rev 12.6.29  帳票データの閉店店舗対応 by 吉村
'*				: Rev 12.7.9   閉店店舗基準日を対象期間From-1年→対象期間Fromに変更 by 田坂
'************************************************************************
Dim xTenpoKbn
Dim xintFCKbn
Dim xstrTenpoCSV
Dim xblnSQuart
Dim xblnHeiten
Dim xstrDateF
Dim xarrTempTenpo
Dim xAllList
Dim xCurList
Dim xHeitenList()
Dim xIdx
Dim xIdx2
Dim xIdx3
Dim xFlg
	
	xintFCKbn = Right(Trim(CStr(Session("PROCID"))), 1)
	
	If InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0 Then
		'選択なし
		xarrTempTenpo = Request("selTenpo")
		xTenpoKbn = 0		'店舗区分(0:店舗)
		xblnSQuart = False	'ｼﾝｸﾞﾙｸｫｰﾄﾌﾗｸﾞ(False:ｼﾝｸﾞﾙｸｫｰﾄで囲まない)
		xblnHeiten = True	'閉店店舗ﾌﾗｸﾞ(True:閉店店舗含む)
		xstrDateF = Request("TaisyoFrom_Year") & "/" & Request("TaisyoFrom_Month") & "/" & Request("TaisyoFrom_Day")
		
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), xTenpoKbn, xintFCKbn, xstrTenpoCSV, xblnSQuart, xblnHeiten, xstrDateF, False) Then
			call csOutputLogTxt(err.number, "cfGetTenpoCSV(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",SESSION("PROCID"))
			call asErrorHTML(99)
		End if
		xAllList = Split(Trim(xstrTenpoCSV), ",")
		xarrTempTenpo = xstrTenpoCSV
		
		xblnHeiten = False	'閉店店舗ﾌﾗｸﾞ(False:閉店店舗含まない)
		If Not cfGetTenpoCSV(aplngKigyoCd, Session("LogonId"), xTenpoKbn, xintFCKbn, xstrTenpoCSV, xblnSQuart, xblnHeiten, xstrDateF, False) Then
			call csOutputLogTxt(err.number, "cfGetTenpoCSV(crw.asp):" & err.Description & "【SQL】" & xStr, "Error",SESSION("PROCID"))
			call asErrorHTML(99)
		End if
		xCurList = Split(Trim(xstrTenpoCSV), ",")
		
		Select Case xintFCKbn
			Case "0"	'★ 通常企業 ★
				'自企業のデータのみ出力
				Redim apTaisyoKigyo(COL_MAX,0)
				
				apTaisyoKigyo(COL_KIGYO,0) = aplngKigyoCd
				apTaisyoKigyo(COL_TENPO,0) = xarrTempTenpo
			Case "3"	'★ SVR ★
				'"選択無し"を選択 ⇒ 全店舗を対象
				For xIdx = 0 To UBound(xAllList)
					Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
					apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xAllList(xIdx)),8))
					apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xAllList(xIdx)),4))
				Next
		End Select
		
		xIdx3 = 0
		For xIdx = 0 To UBound(xAllList)
			xFlg = True
			For xIdx2 = 0 To UBound(xCurList)
				If Trim(xAllList(xIdx)) = Trim(xCurList(xIdx2)) Then
					xFlg = False
					Exit For
				End If
			Next
			If xFlg Then
				Redim preserve xHeitenList(xIdx3)
				xHeitenList(xIdx3) = Trim(xAllList(xIdx))
				xIdx3 = xIdx3 + 1
			End If
		Next
		Redim apHeitenList(COL_MAX,0)
		apHeitenList(COL_KIGYO,0) = ""
		apHeitenList(COL_TENPO,0) = ""
		Select Case xintFCKbn
			Case "0"	'★ 通常企業 ★
				'自企業のデータのみ出力
				apHeitenList(COL_KIGYO,0) = aplngKigyoCd
				apHeitenList(COL_TENPO,0) = Join(xHeitenList, ",")
			Case "3"	'★ SVR ★
				'"選択無し"を選択 ⇒ 全店舗を対象
				For xIdx = 0 To UBound(xHeitenList)
					Redim preserve apHeitenList(COL_MAX,xIdx)
					apHeitenList(COL_KIGYO,xIdx) = Clng(left(trim(xHeitenList(xIdx)),8))
					apHeitenList(COL_TENPO,xIdx) = clng(right(trim(xHeitenList(xIdx)),4))
				Next
		End Select
		
	Else
		Select Case xintFCKbn
			Case "0"	'★ 通常企業 ★
				'自企業のデータのみ出力
				Redim apTaisyoKigyo(COL_MAX,0)
				
				apTaisyoKigyo(COL_KIGYO,0) = aplngKigyoCd
				apTaisyoKigyo(COL_TENPO,0) = Request("selTenpo")
										
			Case "3"	'★ SVR ★
				xarrTempTenpo = Split(Trim(CStr(Request("selTenpo"))),",")
				For xIdx = 0 To UBound(xarrTempTenpo)
					Redim preserve apTaisyoKigyo(COL_MAX,xIdx)
					apTaisyoKigyo(COL_KIGYO,xIdx) = Clng(left(trim(xarrTempTenpo(xIdx)),8))
					apTaisyoKigyo(COL_TENPO,xIdx) = clng(right(trim(xarrTempTenpo(xIdx)),4))
				Next
		End Select
		Redim apHeitenList(COL_MAX,0)
		apHeitenList(COL_KIGYO,0) = ""
		apHeitenList(COL_TENPO,0) = ""
	End if
End Sub


Function afGetData
'************************************************************************
'*	関数名		: afGetData
'*	機能概要	: 対象ﾃﾞｰﾀ取得
'*	引数		: なし
'*	戻り値		: True:正常時、False:異常時
'*	備考		:
'*	更新履歴	: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL
Dim xZenDateF
Dim xZenDateT
Dim xCnt
Dim xSqlKigyoTenpo
Dim xSqlHeitenList
Dim xIdx
Dim xHedDate	'帳票ﾍｯﾀﾞｰ

Dim xstrJoinSql
Dim xstrItemKigyoCD_L
Dim xstrItemKigyoNM_L
Dim xstrItemKigyoDisp_R
Dim xstrItemTenpoNM

	afGetData = false
	
	On error Resume Next
	
	xZenDateF=Format(DateAdd("yyyy",-1,apstrDateF),"yyyy/mm/dd")
	xZenDateT=Format(DateAdd("yyyy",-1,apstrDateT),"yyyy/mm/dd")
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	'ﾍｯﾀﾞ
	xHedDate = left(apstrDateF,4) & "年" & mid(apstrDateF,6,2) & "月" & right(apstrDateF,2) & "日"
	'FROM～TOが同じ日
	if apstrDateF = apstrDateT then
		xHedDate = xHedDate & "（" & Format(apstrDateF,"aaa") & "）" 
	else
		xHedDate = xHedDate & " ～ " & left(apstrDateT,4) & "年" & mid(apstrDateT,6,2) & "月" & right(apstrDateT,2) & "日"
	end if

	'企業・店舗 Where句作成
	xSqlKigyoTenpo = ""
	if apstrPrcID = "GAR540" then
		xSqlKigyoTenpo = xSqlKigyoTenpo & " WHERE 企業CD=" & apTaisyoKigyo(COL_KIGYO,xIdx)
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
	
	xSqlHeitenList = ""
	If InStr(Trim(CStr(Request("selTenpo"))), "NOSELECT") <> 0 Then
		If apHeitenList(COL_KIGYO,0) <> "" And apHeitenList(COL_TENPO,0) <> "" Then
			If apstrPrcID = "GAR540" Then
				xSqlHeitenList = xSqlHeitenList & " AND 企業CD=" & apHeitenList(COL_KIGYO,0)
				xSqlHeitenList = xSqlHeitenList & " AND 店舗CD IN (" & apHeitenList(COL_TENPO,0) & ") "
			Else
			For xIdx = 0 To ubound(apTaisyoKigyo,2)
				if xIdx = 0 then
					xSqlHeitenList = xSqlHeitenList & " AND ((企業CD=" & apHeitenList(COL_KIGYO,xIdx)
					xSqlHeitenList = xSqlHeitenList & " AND 店舗CD IN (" & apHeitenList(COL_TENPO,xIdx) & ")) "
					
				else
					xSqlHeitenList = xSqlHeitenList & " OR (企業CD=" & apHeitenList(COL_KIGYO,xIdx)
					xSqlHeitenList = xSqlHeitenList & " AND 店舗CD IN (" & apHeitenList(COL_TENPO,xIdx) & ")) "
				end if
			Next
					xSqlHeitenList = xSqlHeitenList & " ) "
			End If
		End If
	End If
	'call csOutputLogTxt(err.number, "afGetData(crw.asp):" & err.Description & "【xSqlHeitenList】" & xSqlHeitenList, "Debug",SESSION("PROCID"))

	xSql = "INSERT INTO SVA_売上日計 (SESSIONID,作成日時,企業CD,地区CD,地区名称,店舗CD,店舗名称"
	xSql = xSql & ",珈琲売上実績,珈琲前年実績,珈琲販売KG,珈琲前年販売KG"
	xSql = xSql & ",その他物販売上実績,その他物販前年実績,喫茶売上実績,喫茶前年実績"
	xSql = xSql & ",売上予算,物販客数,喫茶客数,開始日,終了日,新店ﾌﾗｸﾞ,地区新店ﾌﾗｸﾞ,対象日,出力区分)"
	xSql = xSql & " SELECT '" & apstrSessionID & "','" & apstrSysDate & "'"
	xSql = xSql & ",M_店舗.企業CD,M_店舗.地区CD,M_地区.地区名称,M_店舗.店舗CD,M_店舗.店舗名称"
	xSql = xSql & ",IsNull(珈琲豆売上,0),IsNull(前年珈琲豆売上,0),IsNull(珈琲豆KG,0),IsNull(前年珈琲豆KG,0)"
	xSql = xSql & ",IsNull(物販売上,0),IsNull(前年物販売上,0),IsNull(TBL_喫茶.喫茶売上,0),IsNull(前年喫茶売上,0)"
	xSql = xSql & ",IsNull(予算,0),IsNull(物販客数,0),IsNull(喫茶客数,0),IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,''),IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ終了日付,'9999/99/99')"
	xSql = xSql & ",CASE WHEN IsNull(M_店舗詳細.ASPITﾃﾞｰﾀ開始日付,'')>'" & xZenDateF & "' THEN 1 ELSE 0 END,0"
	xSql = xSql & ",'" & xHedDate & "'"
	xSql = xSql & ",0 " '出力区分　0：明細
	xSql = xSql & " FROM (SELECT * FROM M_店舗 "
	xSql = xSql & xSqlKigyoTenpo
	xSql = xSql & " AND 店舗区分=0) M_店舗" 
	'店舗詳細ﾏｽﾀJOIN
	xSql = xSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD=M_店舗詳細.企業CD AND M_店舗.店舗CD=M_店舗詳細.店舗CD"
	'企業ﾏｽﾀJOIN
	xSql = xSql & " LEFT JOIN M_企業 ON M_店舗.企業CD=M_企業.企業CD"
	'地区ﾏｽﾀJOIN
	xSql = xSql & " LEFT JOIN M_地区 ON M_店舗.企業CD=M_地区.企業CD AND M_店舗.地区CD=M_地区.地区CD"
	'本年珈琲豆売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT TBL_珈琲豆MF.企業CD,TBL_珈琲豆MF.店舗CD,SUM(珈琲豆売上) 珈琲豆売上,SUM(珈琲豆KG) 珈琲豆KG"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,売上日,伝票時間帯,連番,SUM(金額) 珈琲豆売上,SUM(内容量)/1000 珈琲豆KG FROM A_ｻﾝｴﾊﾞｰ売上伝票MF"
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND ﾒﾆｭｰ部門CD=101 GROUP BY 企業CD,店舗CD,売上日,伝票時間帯,連番) TBL_珈琲豆MF"
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_珈琲豆HF"
	xSql = xSql & " ON TBL_珈琲豆MF.企業CD=TBL_珈琲豆HF.企業CD AND TBL_珈琲豆MF.店舗CD=TBL_珈琲豆HF.店舗CD" 
	xSql = xSql & " AND TBL_珈琲豆MF.売上日=TBL_珈琲豆HF.売上日 AND TBL_珈琲豆MF.伝票時間帯=TBL_珈琲豆HF.伝票時間帯 AND TBL_珈琲豆MF.連番=TBL_珈琲豆HF.連番" 
	xSql = xSql & " WHERE TBL_珈琲豆HF.売上区分=1 GROUP BY TBL_珈琲豆MF.企業CD,TBL_珈琲豆MF.店舗CD) TBL_珈琲豆"
	xSql = xSql & " ON M_店舗.企業CD=TBL_珈琲豆.企業CD AND M_店舗.店舗CD=TBL_珈琲豆.店舗CD"
	'前年珈琲豆売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT TBL_珈琲豆MF.企業CD,TBL_珈琲豆MF.店舗CD,SUM(珈琲豆売上) 前年珈琲豆売上,SUM(珈琲豆KG) 前年珈琲豆KG"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,売上日,伝票時間帯,連番,SUM(金額) 珈琲豆売上,SUM(内容量)/1000 珈琲豆KG FROM A_ｻﾝｴﾊﾞｰ売上伝票MF"
	
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & xZenDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & xZenDateF & "' AND '" & xZenDateT & "'"
	end if
	xSql = xSql & " AND ﾒﾆｭｰ部門CD=101 GROUP BY 企業CD,店舗CD,売上日,伝票時間帯,連番) TBL_珈琲豆MF"
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_珈琲豆HF"
	xSql = xSql & " ON TBL_珈琲豆MF.企業CD=TBL_珈琲豆HF.企業CD AND TBL_珈琲豆MF.店舗CD=TBL_珈琲豆HF.店舗CD" 
	xSql = xSql & " AND TBL_珈琲豆MF.売上日=TBL_珈琲豆HF.売上日 AND TBL_珈琲豆MF.伝票時間帯=TBL_珈琲豆HF.伝票時間帯 AND TBL_珈琲豆MF.連番=TBL_珈琲豆HF.連番" 
	xSql = xSql & " WHERE TBL_珈琲豆HF.売上区分=1 GROUP BY TBL_珈琲豆MF.企業CD,TBL_珈琲豆MF.店舗CD) TBL_前年珈琲豆"
	xSql = xSql & " ON M_店舗.企業CD=TBL_前年珈琲豆.企業CD AND M_店舗.店舗CD=TBL_前年珈琲豆.店舗CD"
	'本年その他物販売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT TBL_物販MF.企業CD,TBL_物販MF.店舗CD,SUM(物販売上) 物販売上"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,売上日,伝票時間帯,連番,SUM(金額) 物販売上 FROM A_ｻﾝｴﾊﾞｰ売上伝票MF"
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND ﾒﾆｭｰ部門CD<>101 GROUP BY 企業CD,店舗CD,売上日,伝票時間帯,連番) TBL_物販MF"
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_物販HF"
	xSql = xSql & " ON TBL_物販MF.企業CD=TBL_物販HF.企業CD AND TBL_物販MF.店舗CD=TBL_物販HF.店舗CD" 
	xSql = xSql & " AND TBL_物販MF.売上日=TBL_物販HF.売上日 AND TBL_物販MF.伝票時間帯=TBL_物販HF.伝票時間帯 AND TBL_物販MF.連番=TBL_物販HF.連番" 
	xSql = xSql & " WHERE TBL_物販HF.売上区分=1 GROUP BY TBL_物販MF.企業CD,TBL_物販MF.店舗CD) TBL_物販"
	xSql = xSql & " ON M_店舗.企業CD=TBL_物販.企業CD AND M_店舗.店舗CD=TBL_物販.店舗CD"
	'前年その他物販売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT TBL_物販MF.企業CD,TBL_物販MF.店舗CD,SUM(物販売上) 前年物販売上"
	xSql = xSql & " FROM (SELECT 企業CD,店舗CD,売上日,伝票時間帯,連番,SUM(金額) 物販売上 FROM A_ｻﾝｴﾊﾞｰ売上伝票MF"
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & xZenDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & xZenDateF & "' AND '" & xZenDateT & "'"
	end if
	xSql = xSql & " AND ﾒﾆｭｰ部門CD<>101 GROUP BY 企業CD,店舗CD,売上日,伝票時間帯,連番) TBL_物販MF"
	xSql = xSql & " LEFT JOIN A_ｻﾝｴﾊﾞｰ売上伝票HF TBL_物販HF"
	xSql = xSql & " ON TBL_物販MF.企業CD=TBL_物販HF.企業CD AND TBL_物販MF.店舗CD=TBL_物販HF.店舗CD" 
	xSql = xSql & " AND TBL_物販MF.売上日=TBL_物販HF.売上日 AND TBL_物販MF.伝票時間帯=TBL_物販HF.伝票時間帯 AND TBL_物販MF.連番=TBL_物販HF.連番" 
	xSql = xSql & " WHERE TBL_物販HF.売上区分=1 GROUP BY TBL_物販MF.企業CD,TBL_物販MF.店舗CD) TBL_前年物販"
	xSql = xSql & " ON M_店舗.企業CD=TBL_前年物販.企業CD AND M_店舗.店舗CD=TBL_前年物販.店舗CD"
	'物販客数JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(客数) 物販客数 FROM A_ｻﾝｴﾊﾞｰ売上伝票HF "
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND 売上区分=1 GROUP BY 企業CD,店舗CD) TBL_物販客数 " 
	xSql = xSql & " ON M_店舗.企業CD=TBL_物販客数.企業CD AND M_店舗.店舗CD=TBL_物販客数.店舗CD"
	'本年喫茶売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(伝票合計金額) 喫茶売上,SUM(客数) 喫茶客数 FROM A_ｻﾝｴﾊﾞｰ売上伝票HF "
	xSql = xSql & xSqlKigyoTenpo

	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " AND 売上区分=0 GROUP BY 企業CD,店舗CD) TBL_喫茶 " 
	xSql = xSql & " ON M_店舗.企業CD=TBL_喫茶.企業CD AND M_店舗.店舗CD=TBL_喫茶.店舗CD"
	'前年喫茶売上JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(伝票合計金額) 前年喫茶売上 FROM A_ｻﾝｴﾊﾞｰ売上伝票HF "
	xSql = xSql & xSqlKigyoTenpo

	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & xZenDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & xZenDateF & "' AND '" & xZenDateT & "'"
	end if
	xSql = xSql & " AND 売上区分=0 GROUP BY 企業CD,店舗CD) TBL_前年喫茶 " 
	xSql = xSql & " ON M_店舗.企業CD=TBL_前年喫茶.企業CD AND M_店舗.店舗CD=TBL_前年喫茶.店舗CD"
	'本年予算JOIN
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,店舗CD,SUM(金額) 予算 FROM A_日別売上予算F "
	xSql = xSql & xSqlKigyoTenpo
	if apstrDateF = apstrDateT then
		xSql = xSql & " AND 売上日='" & apstrDateF & "'"
	else
		xSql = xSql & " AND 売上日 BETWEEN '" & apstrDateF & "' AND '" & apstrDateT & "'"
	end if
	xSql = xSql & " GROUP BY 企業CD,店舗CD) TBL_予算 " 
	xSql = xSql & " ON M_店舗.企業CD=TBL_予算.企業CD AND M_店舗.店舗CD=TBL_予算.店舗CD"
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If
	
	objConn.execute xSql
	
	if err<>0 then
		call asErrorHTML(99)
		exit Function
	end if
	
'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(5)
'☆☆☆　Satus表示　☆☆☆☆
	
	If xSqlHeitenList <> "" Then
		xSql = "DELETE FROM SVA_売上日計"
		xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "'"
		xSql = xSql & " AND 作成日時='" & apstrSysDate & "'"
		xSql = xSql & xSqlHeitenList
		xSql = xSql & " AND ISNULL(珈琲売上実績, 0)=0"
		xSql = xSql & " AND ISNULL(珈琲前年実績, 0)=0"
		xSql = xSql & " AND ISNULL(珈琲販売KG, 0)=0"
		xSql = xSql & " AND ISNULL(珈琲前年販売KG, 0)=0"
		xSql = xSql & " AND ISNULL(その他物販売上実績, 0)=0"
		xSql = xSql & " AND ISNULL(その他物販前年実績, 0)=0"
		xSql = xSql & " AND ISNULL(喫茶売上実績, 0)=0"
		xSql = xSql & " AND ISNULL(喫茶前年実績, 0)=0"
		xSql = xSql & " AND ISNULL(売上予算, 0)=0"
		xSql = xSql & " AND ISNULL(物販客数, 0)=0"
		xSql = xSql & " AND ISNULL(喫茶客数, 0)=0"
		If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
			Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
		End If
		
		objConn.execute xSql
		
		if err<>0 then
			call asErrorHTML(99)
			exit Function
		end if
	End If
	
	xCnt=0
	
	xSql = " UPDATE SVA_売上日計 SET 地区新店ﾌﾗｸﾞ = ｶｳﾝﾄ FROM SVA_売上日計"
	xSql = xSql & " LEFT JOIN (SELECT 企業CD,地区CD,SUM(新店ﾌﾗｸﾞ) ｶｳﾝﾄ FROM SVA_売上日計"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
	xSql = xSql & " GROUP BY 企業CD,地区CD) TBL_ｶｳﾝﾄ"
	xSql = xSql & " ON SVA_売上日計.企業CD=TBL_ｶｳﾝﾄ.企業CD"
	xSql = xSql & " AND SVA_売上日計.地区CD=TBL_ｶｳﾝﾄ.地区CD"
	xSql = xSql & " WHERE SESSIONID='" & apstrSessionID & "' AND 作成日時='" & apstrSysDate & "'"
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	objConn.execute xSql,xCnt
	
	if err<>0 then
		call asErrorHTML(99)
		exit Function
	end if
	
	if xCnt=0 then
		call asErrorHTML(SQL_DATA_NONE)
		exit Function
	end if

'↓
	'----------------------------------------------
	'　企業情報をUPDATE
	'----------------------------------------------		
	'----------------------------------------------
	'　帳票表示設定を取得
	'----------------------------------------------
	If Not cfGetRptDispConf(aplngKigyoCd, apstrTenpoCd, apstrKigyoKbn, "WK_TBL", "企業CD", "店舗CD" _
						, xstrJoinSql, xstrItemKigyoCD_L, xstrItemKigyoNM_L, xstrItemKigyoDisp_R _
						, xstrItemTenpoNM, False) Then
		'エラー
		call asErrorHTML(99)
		Call csOutputLogTxt(err.number, "afInsertWkData(crw.asp):帳票表示設定取得エラー(" & err.Description & ")", "Error","gar540")
		Exit Function
	End If

	xSql = ""	
	xSql = xSql & "UPDATE SVA_売上日計 set "
	xSql = xSql & " 企業CDL=WK_企業CDL"
	xSql = xSql & ",企業名称L=WK_企業名称L"
	xSql = xSql & ",店舗名称=WK_店舗名称"
	
	xSql = xSql & " FROM ("
	xSql = xSql & " select SESSIONID,作成日時,WK_TBL.企業CD,WK_TBL.店舗CD"
	xSql = xSql & "," & xstrItemKigyoCD_L & " WK_企業CDL," & xstrItemKigyoNM_L & " WK_企業名称L"
	xSql = xSql & "," & xstrItemKigyoDisp_R & " WK_企業名称R"
	xSql = xSql & "," & xstrItemTenpoNM & " WK_店舗名称 "

	xSql = xSql & " from SVA_売上日計 WK_TBL "
	xSql = xSql & xstrJoinSql
	xSql = xSql & ") WK_TBL"

	xSql = xSql & " WHERE WK_TBL.SESSIONID=SVA_売上日計.SESSIONID"
	xSql = xSql & "   and WK_TBL.作成日時= SVA_売上日計.作成日時"
	xSql = xSql & "   and WK_TBL.企業CD=SVA_売上日計.企業CD"
	xSql = xSql & "   and WK_TBL.店舗CD=SVA_売上日計.店舗CD"
	xSql = xSql & "   and SVA_売上日計.SESSIONID = '" & apstrSessionID & "'"
	xSql = xSql & "   and SVA_売上日計.作成日時  = '" & apstrSysDate & "'"
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If
	
	objConn.execute xSql,xCnt
				
	if err<>0 or xCnt=0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar540")
		call asErrorHTML(99)
		exit function
	end if


	'既存店地区計作成
	xSql = "INSERT INTO SVA_売上日計 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,店舗CD,店舗名称"
	xSql = xSql & ",珈琲売上実績,珈琲前年実績,珈琲販売KG,珈琲前年販売KG"
	xSql = xSql & ",その他物販売上実績,その他物販前年実績,喫茶売上実績,喫茶前年実績"
	xSql = xSql & ",売上予算,物販客数,喫茶客数,開始日,終了日,新店ﾌﾗｸﾞ,地区新店ﾌﾗｸﾞ,対象日,出力区分)"
	xSql = xSql & " select "
	xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,9999,''"
	xSql = xSql & ",sum(珈琲売上実績),sum(珈琲前年実績),sum(珈琲販売KG),sum(珈琲前年販売KG)"
	xSql = xSql & ",sum(その他物販売上実績),sum(その他物販前年実績),sum(喫茶売上実績),sum(喫茶前年実績)"
	xSql = xSql & ",sum(売上予算),sum(物販客数),sum(喫茶客数),'','',0,0,対象日, 1 "				
	xSql = xSql & " from SVA_売上日計 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " and  出力区分 = 0 "
	xSql = xSql & " and  新店ﾌﾗｸﾞ = 0 "
	xSql = xSql & " and  地区新店ﾌﾗｸﾞ > 0 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	xSql = xSql & "          地区CD, "
	xSql = xSql & "          地区名称, "
	xSql = xSql & "          対象日, "
	xSql = xSql & "          出力区分 "
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	objConn.execute xSql,xCnt
				
	if err<>0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar540")
		call asErrorHTML(99)
		exit function
	end if

	'地区計作成
	xSql = "INSERT INTO SVA_売上日計 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,店舗CD,店舗名称"
	xSql = xSql & ",珈琲売上実績,珈琲前年実績,珈琲販売KG,珈琲前年販売KG"
	xSql = xSql & ",その他物販売上実績,その他物販前年実績,喫茶売上実績,喫茶前年実績"
	xSql = xSql & ",売上予算,物販客数,喫茶客数,開始日,終了日,新店ﾌﾗｸﾞ,地区新店ﾌﾗｸﾞ,対象日,出力区分)"
	xSql = xSql & " select "
	xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,9999,''"
	xSql = xSql & ",sum(珈琲売上実績),sum(珈琲前年実績),sum(珈琲販売KG),sum(珈琲前年販売KG)"
	xSql = xSql & ",sum(その他物販売上実績),sum(その他物販前年実績),sum(喫茶売上実績),sum(喫茶前年実績)"
	xSql = xSql & ",sum(売上予算),sum(物販客数),sum(喫茶客数),'','',1,0,対象日, 2 "	'新店フラグを1とする（並び順制御）				
	xSql = xSql & " from SVA_売上日計 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " and  出力区分 = 0 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	xSql = xSql & "          地区CD, "
	xSql = xSql & "          地区名称, "
	xSql = xSql & "          対象日, "
	xSql = xSql & "          出力区分 "
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	objConn.execute xSql,xCnt
				
	if err<>0 or xCnt=0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar540")
		call asErrorHTML(99)
		exit function
	end if

	'総合計作成
	xSql = "INSERT INTO SVA_売上日計 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,店舗CD,店舗名称"
	xSql = xSql & ",珈琲売上実績,珈琲前年実績,珈琲販売KG,珈琲前年販売KG"
	xSql = xSql & ",その他物販売上実績,その他物販前年実績,喫茶売上実績,喫茶前年実績"
	xSql = xSql & ",売上予算,物販客数,喫茶客数,開始日,終了日,新店ﾌﾗｸﾞ,地区新店ﾌﾗｸﾞ,対象日,出力区分)"
	xSql = xSql & " select "
	xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L,MAX(地区CD),'',9999,''" '地区CDを最大値とする（地区CDでブレークさせない為）
	xSql = xSql & ",sum(珈琲売上実績),sum(珈琲前年実績),sum(珈琲販売KG),sum(珈琲前年販売KG)"
	xSql = xSql & ",sum(その他物販売上実績),sum(その他物販前年実績),sum(喫茶売上実績),sum(喫茶前年実績)"
	xSql = xSql & ",sum(売上予算),sum(物販客数),sum(喫茶客数),'','',1,0,対象日, 3 "	'新店フラグを1とする（並び順制御）				
	xSql = xSql & " from SVA_売上日計 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " and  出力区分 = 0 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	xSql = xSql & "          対象日, "
	xSql = xSql & "          出力区分 "
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	objConn.execute xSql,xCnt
				
	if err<>0 or xCnt=0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar540")
		call asErrorHTML(99)
		exit function
	end if
	
	'既存店合計作成
	xSql = "INSERT INTO SVA_売上日計 (SESSIONID,作成日時,企業CD,企業CDL,企業名称L,地区CD,地区名称,店舗CD,店舗名称"
	xSql = xSql & ",珈琲売上実績,珈琲前年実績,珈琲販売KG,珈琲前年販売KG"
	xSql = xSql & ",その他物販売上実績,その他物販前年実績,喫茶売上実績,喫茶前年実績"
	xSql = xSql & ",売上予算,物販客数,喫茶客数,開始日,終了日,新店ﾌﾗｸﾞ,地区新店ﾌﾗｸﾞ,対象日,出力区分)"
	xSql = xSql & " select "
	xSql = xSql & " SESSIONID,作成日時,企業CD,企業CDL,企業名称L" '地区CDを最大値とする（地区CDでブレークさせない為）
	xSql = xSql & " ,(select MAX(地区CD) " '地区CDを最大値とする（地区CDでブレークさせない為）
	xSql = xSql & " from SVA_売上日計 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " and  出力区分 = 0) as 地区CD "
	xSql = xSql & " ,'',9999,''"
	xSql = xSql & ",sum(珈琲売上実績),sum(珈琲前年実績),sum(珈琲販売KG),sum(珈琲前年販売KG)"
	xSql = xSql & ",sum(その他物販売上実績),sum(その他物販前年実績),sum(喫茶売上実績),sum(喫茶前年実績)"
	xSql = xSql & ",sum(売上予算),sum(物販客数),sum(喫茶客数),'','',1,0,対象日, 4 "	'新店フラグを1とする（並び順制御）				
	xSql = xSql & " from SVA_売上日計 "
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " and  出力区分 = 1 "
	xSql = xSql & " group by SESSIONID, "
	xSql = xSql & "          作成日時, "
	xSql = xSql & "          企業CD, "
	xSql = xSql & "          企業CDL, "
	xSql = xSql & "          企業名称L, "
	xSql = xSql & "          対象日, "
	xSql = xSql & "          出力区分 "
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afGetData(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If

	objConn.execute xSql,xCnt
				
	if err<>0 then
		call csOutputLogTxt(err.number, "afWkUpdate(crw.asp):" & err.Description & "【SQL】" & xSql, "Error","gar540")
		call asErrorHTML(99)
		exit function
	end if

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆
	
	afGetData = true

end Function


function afOpenRpt()
'************************************************************************
'*	関数名		: function afOpenRpt() 
'*	機能概要	: ﾚﾎﾟｰﾄ表示
'*	引数		: 無し
'*	戻り値		: 無し
'*	備考		:
'*	更新履歴	: 2001/09/18 Ver 001 版数を001とする  by 中本
'************************************************************************
Dim xSql		'SQL
'Dim xHedDate	'帳票ﾍｯﾀﾞｰ
Dim xobjSvf					'帳票エンジン

'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_Bar(1)
'☆☆☆　Satus表示　☆☆☆☆

	xSql = ""
	xSql = xSql & "SELECT *"
	xSql = xSql & "     , RIGHT('00000000' + CONVERT(Varchar,企業CD), 8) AS 改ページキー"	
	xSql = xSql & "  FROM SVA_売上日計"
	xSql = xSql & " where SESSIONID = '" & apstrSessionID & "' and 作成日時 = '" & apstrSysDate & "'"
	xSql = xSql & " ORDER BY 企業CD,地区CD,新店ﾌﾗｸﾞ,店舗CD, 出力区分"
	If (Request.ServerVariables("SERVER_NAME") = "cos100") Then
		Call csOutputLogTxt(err.number, "afOpenRpt(crw.asp):【SQL】" & xSql, "Debug", SESSION("PROCID"))
	End If
		
'ｴﾗｰ時も次のｽﾃｯﾌﾟへ進む
On Error Resume Next

	'SVF作成
	'★★★★ここから★★★★★
	Set xobjSvf = New SvfAccessor
	
	'レイアウトファイル名
	xobjSvf.pLayoutFileName = "gar540.xml"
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
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
%>
<script language="javascript">
<!--
	ajPrevOn();
//-->
</script>
<%
				
	'★★★★ここまで★★★★★
	'帳票表示HTMLの生成
	If bRunSuccess Then
		Call SendActiveXHTML_PDF(False, "parent.fraCommand.afPreview(2);")
	Else
		Call SendRunReportError()
	End If
	Call CloseAndCleanup()

	afOpenRpt = SQL_SUCCESS

end function


Sub asErrorHTML(pError)
'************************************************************************
'*	関数名		: Sub asErrorHTML() 
'*	機能概要	: DBエラー時のHTML文作成
'*	引数		: apintError(IN):SQL_DATA_NONE･･･ﾃﾞｰﾀ無し・SQL_NG･･･ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
'*	備考		:
'*	更新履歴	: 2004/10/29 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg  'エラーメッセージ
	
	'エラー分別
	select case pError
	case SQL_DATA_NONE
		xMsg = "検索データはありませんでした"
	case else
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select

	if cint(pError)<>99 then
		'操作監視履歴(検索終了)
		if PG_KANSHI="ON" then
			call cfSrchWriteEndLog(false,apstrSysDate)
		end if
	end if
	
	call cfCloseDatabase

'☆☆☆　Satus表示　☆☆☆☆
	call csSetPGSTATUS_F()
	call csClsPGSTATUS()
'☆☆☆　Satus表示　☆☆☆☆
	
	'HTML作成
%>
<body>

	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td nowrap align="center"><font color="red"><strong><% = xMsg%><strong></font>
	</td></tr>
	</table>

</body>
</html>
	
<%
end sub
%>
