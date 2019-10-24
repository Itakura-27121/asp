<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ?t?@?C?????@  : meisai.asp
'*  ?A???@?@?@?@?@: 001
'*  ?@?\?T?v?@?@?@: ???×?a?E?d?\?|
'*  ?o?l?@?@?@?@?@:
'*  ?X?V???d?@?@?@: 2000/02/22 Ver 001 ?A???d001?A?・?e  by ???{
'*				  : 2010/08/04 Ver 002 表示区分追加 by 樋野
'*              　: Rev 19.7.25  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************

	Dim agstrTblData()				'???o???E?f?[?^
	Dim agblnResultFlg				'???o???E?t???O
	
	dim aglngShiiresakiCd			'?o?p?d?u?aCD
	dim agstrUserId					'?o?pO°≫TID
	
	Dim aglngTotalData				'???o?f?[?^????
	Dim agstrShimeYM				'?÷?N??
	Dim aglngShimeFlg				'締状態表示ﾌﾗｸﾞ
	Dim aglngJdgFlg
	Dim aglngHyojiKbn
	Dim apHyojiKbn

    Dim apReducedTaxRateStartDate   '[M_ｺﾝﾄﾛｰﾙ].[軽減税率開始日]

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->			<% '定数定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->	<% 'VBScript標準関数ファイル（コア機能） %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->

<html>
<head>

<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = BUYING_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

//検索実行後のコマンド画面の変更処理(検索データ有り)
function CommandRedrawOK()
{
	parent.fraCommand.location.href="command.asp?hidCommandPhase=1";
}
//検索実行後のコマンド画面の変更処理(検索データ無し)
function CommandRedrawNone()
{
	parent.fraCommand.location.href="command.asp";
}

-->
</script>
</head>
<%
	'メイン
	call Main
	
sub Main()

    call csChkChgVal("document.frmIchiran.chkSentaku")

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'明細表示
    
    If cfConnectDatabase Then
	    call asMeisaiHTML	
    Else
        call asErrorHTML(1)
    End If

End sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 002
'*  機能概要　: 明細表示のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/22 Ver 001 版数を001とする  by 中本
'*			  : 2010/08/04 Ver 002 表示区分追加 by 樋野
'*          　: Rev 19.7.25  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
	
	dim apWhere				'Where条件
	dim apWhere2			'Where条件
	dim apShimebiWhere		'締日部分のWhere句
	dim aplngIdx			'ループカウンタ

    '[M_ｺﾝﾄﾛｰﾙ]取得処理
    If Not afSelectMControl() Then        
		'エラー
		Call asErrorHTML(1)
		Exit Sub
    End If

	'初期検索時Session変数をセット
	if Request("hidKensakuHoukou") = "" then
		'引継仕入先CD
		aglngShiiresakiCd = clng(Request("hidShiiresakiCd"))
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")

		'引継締年月
		if (Request("Shime_Month") < 10) then
			agstrShimeYM = Request("Shime_Year") & "/" & "0" & Request("Shime_Month")
		else
			agstrShimeYM = Request("Shime_Year") & "/" & Request("Shime_Month")
		end if
	else
		'引継仕入先CD
		aglngShiiresakiCd = Request("hidShiiresakiCd")
		'引継ﾕｰｻﾞID
		agstrUserId = Request("hidUserId")

		'引継締年月
		agstrShimeYM = Request("hidShimeYM")
	end if

	if Request("hidHyojiFlg") = "1" then	'表示あり
		'表示区分
		aglngHyojiKbn = Request("rdoHyojiKbn")
	else									'表示なしのときは、本締
		aglngHyojiKbn = 1			
	end if

	'対象企業検索
	'Where文作成
	apWhere = "WHERE (((M_企業仕入先.仕入先CD)=" & aglngShiiresakiCd & ") AND "
	apWhere = apWhere & "((S_買掛締F.買掛締年月日=('" & agstrShimeYM & "/' + RIGHT(('00' + CONVERT(varchar(2),M_企業仕入先.締日)),2))))) "
	apWhere2 = "WHERE (((M_企業仕入先.仕入先CD)=" & aglngShiiresakiCd & ") AND "
	apWhere2 = apWhere2 & "((S_買掛仮締F.買掛締年月日=('" & agstrShimeYM & "/' + RIGHT(('00' + CONVERT(varchar(2),M_企業仕入先.締日)),2))))) "

	'SQL文作成
	xStr = ""
	'表示区分=全て,本締
	if aglngHyojiKbn = 0 or aglngHyojiKbn = 1  then	
		xStr ="SELECT S_買掛締F.企業CD AS 企業ｺｰﾄﾞ, M_企業.企業略称, M_企業仕入先.支払通知書明細区分 "
		xStr = xStr & ", isnull(M_企業仕入先.買掛締承認区分,0), S_買掛締F.更新日付, NULL, NULL, NULL, 1, 1 "
		xStr = xStr & "FROM (M_企業仕入先 INNER JOIN S_買掛締F ON "
		xStr = xStr & "(M_企業仕入先.企業CD = S_買掛締F.企業CD AND M_企業仕入先.仕入先CD = S_買掛締F.仕入先CD)) "
		xStr = xStr & "INNER JOIN M_企業 ON S_買掛締F.企業CD = M_企業.企業CD "
		xStr = xStr & apWhere
		if aglngHyojiKbn = 1  then
			xStr = xStr & "ORDER BY 企業ｺｰﾄﾞ"
		end if
	end if

	'表示区分=全て
	if aglngHyojiKbn = 0 then
		xStr = xStr & " UNION "
	end if
	
	'表示区分=全て,仮締
	if aglngHyojiKbn = 0 or aglngHyojiKbn = 2 then
		xStr = xStr & " SELECT S_買掛仮締F.企業CD AS 企業ｺｰﾄﾞ, M_企業.企業略称, M_企業仕入先.支払通知書明細区分 "
		xStr = xStr & ", isnull(M_企業仕入先.買掛締承認区分,0), isnull(S_買掛締F.更新日付,0), S_買掛仮締F.仮締承認ﾌﾗｸﾞ " 
		xStr = xStr & ", S_買掛仮締F.仮締処理日時 ,S_買掛仮締F.仮締承認日時 ,2 ,1 "
		xStr = xStr & "FROM (M_企業仕入先 INNER JOIN S_買掛仮締F ON "
		xStr = xStr & "(M_企業仕入先.企業CD = S_買掛仮締F.企業CD AND M_企業仕入先.仕入先CD = S_買掛仮締F.仕入先CD)) "
		xStr = xStr & "INNER JOIN M_企業 ON S_買掛仮締F.企業CD = M_企業.企業CD "
		xStr = xStr & "LEFT  JOIN S_買掛締F ON "
		xStr = xStr & "(S_買掛仮締F.企業CD = S_買掛締F.企業CD AND S_買掛仮締F.仕入先CD = S_買掛締F.仕入先CD) AND "
		xStr = xStr & "(S_買掛仮締F.買掛締年月日 = S_買掛締F.買掛締年月日)"
		xStr = xStr & apWhere2
		xStr = xStr & "ORDER BY 企業ｺｰﾄﾞ"
	end if
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,False)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		call asErrorHTML(0)
		exit sub
	case SQL_NG
		'エラー時、ログ出力
		Call csOutputLogtxt(Err.Number, Err.Description & "：" & xStr, "Error", "gkr100")
		'エラー
		call asErrorHTML(1)
		exit sub
	case else
		call asEditSime
		'表示区分=表示で表示区分≠本締のとき
		if aglngShimeFlg = 1 and apHyojiKbn <> 1 then
			'仮締完了有無判定
			call asEditKari
			if aglngJdgFlg = 0 then
				call asErrorHTML(0)
				exit sub
			end if
		end if
	'HTML文作成
		call asEditHTML
	end select	
End sub
%>
    
<%
Function afSelectMControl()
'************************************************************************
'*  関数名　　: Sub afSelectMControl() 
'*  機能概要　: [M_ｺﾝﾄﾛｰﾙ]取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: Rev 19.7.25  No.18_015 軽減税率対応(s-57) - ③受発注：出力機能 by 力久
'************************************************************************
    Dim xSql
    Dim xDBResult
	
	afSelectMControl = False

    xSql = ""
    xSql = xSql & " SELECT 軽減税率開始日 "
    xSql = xSql & " FROM M_ｺﾝﾄﾛｰﾙ WITH(NOLOCK) "
    xSql = xSql & " WHERE ID = 1 "

    Set xDBResult = cfSelectFirstData(xSql, Nothing, "afSelectMControl(meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        apReducedTaxRateStartDate = xDBResult.FirstData
    Case Else
        'SQL_NG & SQL_DATA_NONE
        Exit Function
    End Select

    afSelectMControl = True


End Function
%>

<%
Sub asEditSime()
'************************************************************************
'*  関数名　　: Sub asEditSime() 
'*  版数　　　: 001
'*  機能概要　: 締め状態表示判定（表示区分の表示有無を判定する）
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/04 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim xIdx
	
	aglngShimeFlg = 0
	for xIdx = 0 to (aglngTotalData - 1)	
		'買掛締承認区分≠0
		if agstrTblData(3,xIdx) <> "0"  then	
			aglngShimeFlg = 1
		end if	
	next

end sub
%>

<%
Sub asEditKari()
'************************************************************************
'*  関数名　　: Sub asEditKari() 
'*  版数　　　: 001
'*  機能概要　: 仮締完了有無判定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/04 Ver 001 版数を001とする  by 樋野
'************************************************************************
	Dim xIdx
	
	aglngJdgFlg = 0	
	
	for xIdx = 0 to (aglngTotalData - 1)
		'仮締データのとき
		if agstrTblData(8,xIdx) = "2"   then
			'本締完了データなし
			if agstrTblData(4,xIdx) = "0"   then
				agstrTblData(9,xIdx) = 1	'表示する
			'本締完了データあり
			else
				agstrTblData(9,xIdx) = 0	'表示しない
			end if
		end if	
	next

	for xIdx = 0 to (aglngTotalData - 1)
		if agstrTblData(9,xIdx) = 1	then
			aglngJdgFlg = 1
		end if
	next

end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 002
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/22 Ver 001 版数を001とする  by 中本
'*			  : 2010/08/04 Ver 002 表示区分追加		by 樋野
'************************************************************************
	'HTML作成
	%>
	<body onload="CommandRedrawOK();">
	<form action="crw.asp" method="post" name="frmIchiran" target="RptWin">
		<center>
<%
		'検索結果データ表示
		call asKekkaTbl
%>
		<input type="hidden" name="hidShiiresakiCd" value="<% = aglngShiiresakiCd %>">
		<input type="hidden" name="hidUserId" value="<% = agstrUserId %>">
		<input type="hidden" name="hidShimeYM" value="<% = agstrShimeYM %>">
		<input type="hidden" name="hidHyojiKbn" value="<%= Request("rdoHyojiKbn") %>">
		<input type="hidden" id="hidReducedTaxRateStartDate" name="hidReducedTaxRateStartDate" value="<%cwStr(apReducedTaxRateStartDate) %>">
	</form>
	</body>
	</html>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub asKekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/24 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2001/11/26 Ver 002 検索条件追加対応(ラジオボタンに変更)  by 宮城
'************************************************************************
	Dim aplngIdx			'ループカウンタ
	Dim aplngSyoribi
	Dim aplngIdx2			'非表示明細件数
	Dim aplngIdx3			'編集用idx

	aplngIdx2 = 0
	
%>
	<table WIDTH="440px" height="26px" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr>
			<td noWrap ALIGN="Right">
				<input type="button" value="全件選択" name="btnChecked_All" style="WIDTH: 90px" onclick="csChkChgVal(true);">
			</td>
			<td width="10px"></td>
			<td noWrap ALIGN="Left">
				<input type="button" value="全件選択解除" name="btnChecked_None" style="WIDTH: 90px" onclick="csChkChgVal(false);">
			</td>
		</tr>
	</table>
	<table WIDTH="440px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bgcolor="<% = BUYING_TABLE_FIELD %>" bordercolor="<% = BUYING_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = BUYING_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = BUYING_TABLE_BORDERCOLORLIGHT %>" rules="all">
		<tr>
			<td noWrap width="70px" height="26px" bgcolor="<% = BUYING_TABLE_TITLE %>" ALIGN="center"><font color="white">選択</font></td>
			<td noWrap width="300px" height="26px" bgcolor="<% = BUYING_TABLE_TITLE %>" ALIGN="center"><font color="white">企業名</font></td>
<%			if aglngShimeFlg = 1 then%>
				<td noWrap width="70px" height="26px" bgcolor="<% = BUYING_TABLE_TITLE %>" ALIGN="center"><font color="white">締状態</font></td>
<%			end if	%>
			<td noWrap width="100px" height="26px" bgcolor="<% = BUYING_TABLE_TITLE %>" ALIGN="center"><font color="white">処理日時</font></td>
			<td noWrap width="240px" height="26px" bgcolor="<% = BUYING_TABLE_TITLE %>" ALIGN="center"><font color="white">出力方法</font></td>
		</tr>
<%		for aplngIdx = 0 to ubound(agstrTblData,2)
			if agstrTblData(9,aplngIdx) = 1 then%>
			<tr>
				<td noWrap width="70px" ALIGN="center">
					<input type="checkbox" name="chkSentaku" value="<% = agstrTblData(0,aplngIdx) %>" checked>
				</td>
				<input type="hidden" name="hidShiirecd" value="<% = agstrTblData(0,aplngIdx) %>">
				<td noWrap width="300px" ALIGN="left">
					<font id="fntShiiresakiNM"><%= cfSetSpace(agstrTblData(1,aplngIdx)) %></font>
					<input type="hidden" name="hidKigyoNM" value="<%= cfSetSpace(agstrTblData(1,aplngIdx))%>">
				</td>
<%				if aglngShimeFlg = 1 then%>
					<td noWrap width="70px" ALIGN="center" >
<%						if agstrTblData(8,aplngIdx) = 1 then%>
							<font id="fntSimeJotai"></font>
<%						else	%>
							<font id="fntSimeJotai">仮</font>
<%						end if	%>
						<input type="hidden" name="hidKigyoNM" value="<%= cfSetSpace(agstrTblData(1,aplngIdx))%>">
					</td>							
<%				end if	%>	

<%				aplngSyoribi = "" %>
<%				if agstrTblData(8,aplngIdx) = 1	then 			'1:本データ,2:仮データ
					aplngSyoribi = agstrTblData(4,aplngIdx)		'更新日付
				else
					select case agstrTblData(3,aplngIdx)		'買掛締承認区分
					'無し
					case "0"
						aplngSyoribi = agstrTblData(6,aplngIdx)	'仮締処理日時
					'有り(承認あり)
					case "1"
						select case agstrTblData(5,aplngIdx)		'仮締承認ＦＧ
						case "0"									'承認なし
							aplngSyoribi = agstrTblData(6,aplngIdx)	'仮締処理日時
						case "1"									'承認あり
							aplngSyoribi = agstrTblData(7,aplngIdx)	'仮締承認日時
						End Select
					'有り(承認なし)
					case "2"
						aplngSyoribi = agstrTblData(6,aplngIdx)	'仮締処理日時
					End Select
				end If
				if aplngSyoribi <> "" then
					aplngSyoribi = MID(aplngSyoribi,6,11)  
				end if %>
				<td noWrap width="100px" ALIGN="center">
					<font id="fntSyoriBi"><%= aplngSyoribi%></font>
				</td>

				<td noWrap width="240px" ALIGN="center">
<%					aplngIdx3 = aplngIdx - aplngIdx2%>
			<%	select case cint(agstrTblData(2,aplngIdx)) 
					case 0%> 
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="1">明細なし
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="2">店舗単位
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="0" checked>伝票単位
<%					case 1%>
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="1" checked>明細なし
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="2">店舗単位
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="0">伝票単位
<%					case 2 %>
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="1">明細なし
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="2" checked>店舗単位
						<input type="radio" name="chkMeisai<%=aplngIdx3%>" value="0">伝票単位
					<%end select%>
				</td>
			</tr>
<%		else
			aplngIdx2 = aplngIdx2 + 1		
		end if		
		next%>
	</table>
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
'*  更新履歴　: 2000/02/22 Ver 001 版数を001とする  by 中本
'************************************************************************
	dim apstrMsg  'エラーメッセージ
	
	'エラー分別
	select case apintError
		case 0
			apstrMsg = "検索データはありませんでした"
		case 1
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
%>
	<body onload="CommandRedrawNone();">
	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><% = apstrMsg%><strong></font>
	</td></tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>

