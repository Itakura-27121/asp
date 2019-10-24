<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="UserActionLog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<%
'************************************************************************
'*  ファイル名　  : comment_meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 発注コメント入力明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************

	'セッションチェック
	if cfSessionChk then 
		'更新
		if cfConnectDatabase then	'DB接続
			call asMain
		else
			call asDispHTML(99)
		end if
	end if

Sub asMain()


	'引渡データ変換
	apstrSessionID = SESSION.SessionID
	apstrWkTime = request("hidWkTime")
	aplngKigyoCd = Session("wk_ComCD")
	aplngTenpoCd = request("hidTenpoCd")
	aplngBumonCd = request("hidBumonCd")
	apHC_ShiireCd = request("hidShiireCd")
	apHC_HaisoPtnCd = request("hidHaisoPtnCd")
	apHC_NouhinKbn = request("hidNouhinKbn")	
	apstrHacchuDay = request("hidHacchuDay")
	apstrDispBaseDay = request("hidBaseDay")
	apstrChkWkUpdateTime = request("hidChkWkUpdateTime")

	select case cstr(Request("hidPhase"))
		case "9"
			'更新処理
			if Not(afUpdateComment) then exit sub
		case else
			'表示データ取得
			if Not(afGetHattyuComment) then exit sub
            '■■■■■操作ログ出力(検索終了時)■■■■■
            Call asPutUserActionLog_Search_End(aplngRecCnt)
			'HTML表示
			call asMeisaiHtml
	end select

end sub
%>
<%
sub asMeisaiHtml()
'************************************************************************
'*  関数名　　    : sub asMeisaiHtml
'*  版数　　　　　: 001
'*  機能概要　　　: 発注コメント入力明細納品日ヘッダー画面を表示
'*  引数　　    　: apstrDate : 日付
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xNouhinBi
Dim xIdx		
Dim xNyuryokuFlg
Dim xID
Dim xRenban
Dim xIndex
	
	call asJavaScript
%>
<body>

	<table align="center" border="0" cellPadding="0" cellSpacing="0" WIDTH="100%">
		<tr>
			<td>
				<table align="center" border="0" cellPadding="0" cellSpacing="0" WIDTH="90%">
					<tr>
						<td width="90%" align="right">
							<font color="red">※入力文字に、特殊文字や絵文字等は対応しておりません。</font>
						</td>
					</tr>
				</table>
			</td>
		</tr>
	<tr><td align="left">
	<form action="comment_meisai.asp" method="post" name="frmMeisai" target="fraMeisai">
	<center>
	<table width="90%" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
	 bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
		<tr height="15px">
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="30px" align="center" nowrap>
				<font color="white">&nbsp;</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="*" align="center" nowrap>
				<font color="white">発注コメント (全角100文字以内)</font>
			</td>

			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="20%" align="center" nowrap>
				<font color="white">最終更新日時</font></td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="7%" align="center" nowrap>
				<font color="white">更新ﾕｰｻﾞID</font></td>
			<td bgcolor="<% = ORDER_TABLE_TITLE %>" width="20%" align="center" nowrap>
				<font color="white">ｺﾒﾝﾄ締日時</font></td>
		</tr>
<%	
	xRenban = 0
	xIndex= 0
	
	for xIdx = 0 to Ubound(apstrHattyuCommentHyojiTbl,2)
		
		'納品日ブレイク処理
		if xNouhinBi <> apstrHattyuCommentHyojiTbl(0,xIdx) then	
		
			'新規コメント入力行を表示
			if xIdx <> 0 and xNyuryokuFlg = 1 then
				'入力可能な新規発注コメント行
				call asHattyuComment(0,xRenban,"","","","",xNouhinBi,"",xIndex)
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
		
			xRenban = 1
			'納品日ヘッダー
			if (apstrHattyuCommentHyojiTbl(1,xIdx) = "o" or apstrHattyuCommentHyojiTbl(1,xIdx) = "To" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Rto") _
			 or (apHC_NouhinKbn = 1 and apstrHattyuCommentHyojiTbl(1,xIdx) <> "" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "x" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "Rx") then
				call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(0,xIdx),1)
			else
				call asNouhinBiHeader(apstrHattyuCommentHyojiTbl(0,xIdx),0)
			end if
		end if
		
	'発注コメント
		if (apstrHattyuCommentHyojiTbl(1,xIdx) = "o" or apstrHattyuCommentHyojiTbl(1,xIdx) = "To" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Ro" or apstrHattyuCommentHyojiTbl(1,xIdx) = "Rto") _
			or (apHC_NouhinKbn = 1 and apstrHattyuCommentHyojiTbl(1,xIdx) <> "" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "x" and apstrHattyuCommentHyojiTbl(1,xIdx) <> "Rx") then
		'入力可能な発注コメント
			if apstrHattyuCommentHyojiTbl(3,xIdx) <> "" then
				'発注コメントデータがある場合
				if apstrHattyuCommentHyojiTbl(5,xIdx) <> "" then
				'締られている場合 入力不可
					call asHattyuComment(2,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = 1
				else
					call asHattyuComment(1,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
					'入力可否フラグ（新規コメント入力行表示判断）
					xNyuryokuFlg = 0
				end if
				
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			else
				'入力可否フラグ（新規コメント入力行表示判断）
				xNyuryokuFlg = 1
			end if			
		else
		'入力不可の発注コメント
			if apstrHattyuCommentHyojiTbl(3,xIdx) <> "" then
				call asHattyuComment(2,xRenban,apstrHattyuCommentHyojiTbl(2,xIdx),apstrHattyuCommentHyojiTbl(3,xIdx),apstrHattyuCommentHyojiTbl(4,xIdx),apstrHattyuCommentHyojiTbl(5,xIdx),apstrHattyuCommentHyojiTbl(0,xIdx),apstrHattyuCommentHyojiTbl(6,xIdx),xIndex)
				
				xRenban = xRenban + 1
				xIndex = xIndex + 1
			end if
			'入力可否フラグ（新規コメント入力行表示判断）
			xNyuryokuFlg = 0
		end if		
		
		'ブレイク用納品日セット
		xNouhinBi = apstrHattyuCommentHyojiTbl(0,xIdx)
		'IDセット
		'xID = apstrHattyuCommentHyojiTbl(6,xIdx)
	next
	
	if xNyuryokuFlg = 1 then
		'入力可能な新規発注コメント行
		call asHattyuComment(0,xRenban,"","","","",apstrHattyuCommentHyojiTbl(0,Ubound(apstrHattyuCommentHyojiTbl,2)),"",xIndex)			
	end if
%>	
		<input type="hidden" name="hidPhase" value="0">
		<input type="hidden" name="hidMeisaiGyosu" value="<%=xIndex%>">
		<input type="hidden" name="hidWkTime" value="<%=apstrWkTime%>">
		<input type="hidden" name="hidTenpoCd" value="<%=aplngTenpoCd%>">
		<input type="hidden" name="hidBumonCd" value="<%=aplngBumonCd%>">
		<input type="hidden" name="hidShiireCd" value="<%=apHC_ShiireCd%>">
		<input type="hidden" name="hidHaisoPtnCd" value="<%=apHC_HaisoPtnCd%>">
		<input type="hidden" name="hidNouhinKbn" value="<%=apHC_NouhinKbn%>">
		<input type="hidden" name="hidHacchuDay" value="<% = apstrHacchuDay %>">
		<input type="hidden" name="hidChkWkUpdateTime" value="<% = apstrChkWkUpdateTime %>">
		
	</table>
</center>

<script Language="JavaScript">
<!--
history.forward();	//ブラウザの戻るボタンを無効化


//-->
</script>
</body>

</html>
<%	

end sub

%>
<%
Sub asNouhinBiHeader(apstrDate,xNyuryokuFlg)
'************************************************************************
'*  関数名　　    : sub asNouhinBiHeader
'*  版数　　　　　: 001
'*  機能概要　　　: 発注コメント入力明細納品日ヘッダー画面を表示
'*  引数　　    　: apstrDate : 日付 xNyuryokuFlg ： 入力フラグ 0:不可 1:可
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************
Dim xBgcolor

	if xNyuryokuFlg = 1 then
		xBgcolor ="0099FF"
	else
		xBgcolor ="8C8C8C"
	end if
%>
		<tr height="15px">
			<td bgcolor="<%=xBgcolor%>" align="left" colspan="6" nowrap>
				<font color="white">&nbsp;納品日：<%=apstrDate & asGetWeekDay(apstrDate)%></font>
			</td>
		</tr>
<%
end sub
%>
<%
Sub asHattyuComment(xFlg,xRenban,xComment,xKoushinBi,xUserId,xCommentShimeNitiji,xNouhinBi,xID,xIndex)
'************************************************************************
'*  関数名　　    : sub asHattyuComment
'*  機能概要　　　: 発注コメント入力明細発注コメント画面を表示
'*  引数　　    　: xFlg					0:新規 1:入力可能  2:入力不可(ﾗﾍﾞﾙ表示)
'*      　　　　　:	xRenban					納品日毎の発注コメント連番 
'*      　　　　　:	xComment				発注コメント
'*      　　　　　:	xKoushinBi				最終更新日時
'*      　　　　　:	xUserId					更新ﾕｰｻﾞID
'*      　　　　　:	xCommentShimeNitiji		ｺﾒﾝﾄ締日時
'*      　　　　　:	xNouhinBi				納品日
'*      　　　　　:	xID						H_発注コメントF.ID
'*      　　　　　:	xIndex					明細毎の連番
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.8.10 発注コメント機能追加対応 by tamura
'************************************************************************

%>
		<tr height="15px">
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="1%" align="center" nowrap>
				<font color="black"><%=xRenban%></font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="*" align="center" nowrap>
				<%if xFlg <> 2 then%>
					<textarea name="txtComment<%=xIndex%>" maxlength="200" cols="50" rows="4" style="width:100%;height:60px;align:left;" onchange="frmMeisai.hidChangeFlg<%=xIndex%>.value=1;"><%=xComment%></textarea>
				<%else%>
					<textarea name="txtComment<%=xIndex%>" maxlength="200" cols="50" rows="4" style="width:100%;height:60px;align:left;background-color:<% = ORDER_TABLE_FIELD %>;" readonly><%=xComment%></textarea>
				<%end if%>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="8%" align="center" nowrap>
				<font color="black">
					<%if xKoushinBi <> "" then %>
						<%=xKoushinBi%>
					<%else%>
						&nbsp;
					<%end if%>
				</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="5%" align="center" nowrap>
				<font color="black">
					<%if xUserId <> "" then %>
						<%=xUserId%>
					<%else%>
						&nbsp;
					<%end if%>
				</font>
			</td>
			<td bgcolor="<% = ORDER_TABLE_FIELD %>" width="8%" align="center" nowrap>
				<font color="black">
					<%if xCommentShimeNitiji <> "" then %>
						<%=xCommentShimeNitiji%>
					<%else%>
						&nbsp;
					<%end if%>
				</font>
			</td>
			<input type ="hidden" name="hidNouhinBi<%=xIndex%>" value="<%=xNouhinBi%>">
			<input type ="hidden" name="hidKoushinBi<%=xIndex%>" value="<%=xKoushinBi%>">
			<input type ="hidden" name="hidID<%=xIndex%>" value="<%=xID%>">
			<input type ="hidden" name="hidChangeFlg<%=xIndex%>" value="0">
		</tr>
<%
end sub
%>
<%
function asGetWeekDay(apstrDate)
'************************************************************************
'*  関数名　　: sub asGetWeekDay(apstrDate) 
'*  版数　　　: 001
'*  機能概要　: 曜日取得
'*  引数　　　: apstrDate : 日付
'*  戻り値　　: 曜日名
'*  備考　　　:
'*  更新履歴　: Rev 12.8.16 新規作成 by tamura
'************************************************************************
	
	select case WeekDay(apstrDate)
	case 1
		asGetWeekDay = "(日)"
	case 2
		asGetWeekDay = "(月)"
	case 3
		asGetWeekDay = "(火)"
	case 4
		asGetWeekDay = "(水)"
	case 5
		asGetWeekDay = "(木)"
	case 6
		asGetWeekDay = "(金)"
	case 7
		asGetWeekDay = "(土)"
	end select		

end function
%>
<%
function afUpdData()
'************************************************************************
'*  関数名      : afUpdData() 
'*  機能概要    : H_発注コメントFにデータ登録
'*  引数        : 無し
'*  戻り値      : True 成功, False 失敗
'*  備考        :
'*  更新履歴    : Rev 12.8.10 新規作成 by tamura
'************************************************************************
	
on error resume next
	
	afUpdData = false
	
	
	call asDisplayMsg(1)
	
	'正常終了
	afUpdData = true
	
End function

%>

