<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 明細画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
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

//-->
</script>
<%

Dim agstrSQL
Dim agintError
Dim agstrData()			'検索データ総数
Dim agblnResultFlg		'検索結果
Dim aglngKigyoCd		'企業コード
Dim agstrUserId			'ﾕｰｻﾞID
Dim agintTenpoCD		'店舗CD
Dim agintBumonCD		'部門CD
Dim agintMeisaiCnt		'明細件数
Dim agstrMeisaiData()	'明細データ格納配列
	
	'DB接続
	if not(cfConnectDatabase) then
		call asDisplayMsg(99)
	else
		'メイン
		call asMain
	end if
	
	'DB接続解除
	call cfCloseDatabase 
	
sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: メイン
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")			'企業コード
	agstrUserId = Session("LogonID")			'ﾕｰｻﾞID
	agintTenpoCD = request("selTenpoList")		'店舗CD
	agintBumonCD = request("selBumonList")		'部門CD
	agintMeisaiCnt = request("hidCnt")			'明細件数
	xPhase = Request("hidPhase")				'フェイズ設定

	select Case xPhase
	Case 0
	'明細表示
		if afGetMeisai() = false then 
			call asDisplayMsg(agintError)
			exit sub
		end if
		
		call asMeisaiHTML
	Case 1
	'更新
		call asGetData
		if afSetData() = false then
			call asDisplayMsg(agintError)
			exit sub
		end if
		call asDisplayMsg(1)
	End select
	
End sub

sub asGetData()
'************************************************************************
'*  関数名　　: asGetData
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
	
	redim agstrMeisaiData(3,agintMeisaiCnt)
	
	for xIdx = 0 to agintMeisaiCnt
		agstrMeisaiData(0,xIdx) = request("hidFlg" & xIdx & "")			'業店判断ﾌﾗｸﾞ
		agstrMeisaiData(1,xIdx) = request("hidHaccyuCD" & xIdx & "")	'発注分類CD
		agstrMeisaiData(2,xIdx) = request("check" & xIdx & "")			'設定有無
	next
	
end sub

function afSetData()
'************************************************************************
'*  関数名　　: afSetData
'*  版数　　　: 001
'*  機能概要　: データ削除＆格納
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xSysDate

'	on error resume next

	afSetData = false
	
	xSysDate = format(now,"yyyy/mm/dd") & " " & format(now,"hh:nn:ss")
	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans	
	
	'==============================削除==================================
	agstrSQL = "DELETE M_部門発注分類選択 WHERE 企業CD = " & aglngKigyoCd
	agstrSQL = agstrSQL & " and 店舗CD = " & agintTenpoCD
	agstrSQL = agstrSQL & " and 部門CD = " & agintBumonCD
		
	if cfExecSql(agstrSQL) = false then
		agintError = 99
		'ﾛｰﾙﾊﾞｯｸ
		objConn.RollbackTrans
		exit function
	end if	
	'===============================END==================================
	
	'===============================更新==================================
	for xIdx = 0 to ubound(agstrMeisaiData,2)
		if agstrMeisaiData(2,xIdx) = "on" then
			
			agstrSQL = "INSERT INTO M_部門発注分類選択 (企業CD,店舗CD,部門CD"
			agstrSQL = agstrSQL & ",発注分類CD,業店判断ﾌﾗｸﾞ"
			agstrSQL = agstrSQL & ",ﾕｰｻﾞID,更新日付) "
			agstrSQL = agstrSQL & " VALUES(" & aglngKigyoCd & "," & agintTenpoCD & "," & agintBumonCD 
			agstrSQL = agstrSQL & "," & agstrMeisaiData(1,xIdx) & "," & agstrMeisaiData(0,xIdx)
			agstrSQL = agstrSQL & ",' " & agstrUserId & "','" & xSysDate & "')"
		
			if cfExecSql(agstrSQL) = false then
				'ﾛｰﾙﾊﾞｯｸ
				agintError = 99
				objConn.RollbackTrans
				exit function
			end if
		end if	
	next
	'===============================END==================================
	'ｺﾐｯﾄ
	objConn.CommitTrans	
	
	afSetData = true
	
end function

function afGetMeisai()
'************************************************************************
'*  関数名　　: afGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xTemp

	afGetMeisai = false
	
on error resume next
	
	agstrSQL = "select 0 as 業店判断ﾌﾗｸﾞ,M_業態発注分類.発注分類CD as 発注分類CD,M_業態発注分類.発注分類名称"
	agstrSQL = agstrSQL & ",CASE WHEN M_部門発注分類選択.発注分類CD IS NULL THEN 0 ELSE 1 END "
	agstrSQL = agstrSQL & " from M_業態発注分類 "
	agstrSQL = agstrSQL & " LEFT JOIN M_部門発注分類選択 ON "
	agstrSQL = agstrSQL & " M_業態発注分類.企業CD = M_部門発注分類選択.企業CD AND "
	agstrSQL = agstrSQL & " M_業態発注分類.発注分類CD = M_部門発注分類選択.発注分類CD AND "
	agstrSQL = agstrSQL & " M_部門発注分類選択.部門CD = " & agintBumonCD & " AND "
	agstrSQL = agstrSQL & " M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 0 AND "
	agstrSQL = agstrSQL & " M_部門発注分類選択.店舗CD = " & agintTenpoCD & " "
	agstrSQL = agstrSQL & " INNER JOIN M_店舗 ON "
	agstrSQL = agstrSQL & " M_業態発注分類.企業CD = M_店舗.企業CD AND "
	agstrSQL = agstrSQL & " M_業態発注分類.業態CD = M_店舗.業態CD "
	agstrSQL = agstrSQL & " WHERE "
	agstrSQL = agstrSQL & " M_業態発注分類.企業CD = " & aglngKigyoCD & " AND "
	agstrSQL = agstrSQL & " M_店舗.店舗CD = " & agintTenpoCD 
	
	agstrSQL = agstrSQL & "UNION "
	
	agstrSQL = agstrSQL & "select 1 as 業店判断ﾌﾗｸﾞ,M_発注分類.発注分類CD as 発注分類CD,M_発注分類.発注分類名称"
	agstrSQL = agstrSQL & ",CASE WHEN M_部門発注分類選択.発注分類CD IS NULL THEN 0 ELSE 1 END"
	agstrSQL = agstrSQL & " from M_発注分類 "
	agstrSQL = agstrSQL & " LEFT JOIN M_部門発注分類選択 ON "
	agstrSQL = agstrSQL & " M_発注分類.企業CD = M_部門発注分類選択.企業CD AND "
	agstrSQL = agstrSQL & " M_発注分類.店舗CD = M_部門発注分類選択.店舗CD AND "
	agstrSQL = agstrSQL & " M_発注分類.発注分類CD = M_部門発注分類選択.発注分類CD AND "
	agstrSQL = agstrSQL & " M_部門発注分類選択.部門CD = " & agintBumonCD & " AND "
	agstrSQL = agstrSQL & " M_部門発注分類選択.業店判断ﾌﾗｸﾞ = 1 "
	agstrSQL = agstrSQL & " WHERE "
	agstrSQL = agstrSQL & " M_発注分類.企業CD = " & aglngKigyoCD & " AND "
	agstrSQL = agstrSQL & " M_発注分類.店舗CD = " & agintTenpoCD 
	agstrSQL = agstrSQL & " order by 業店判断ﾌﾗｸﾞ desc,発注分類CD asc"
	select case cfMkArraySearchData(agstrSql,xTemp,agstrData,false)
	case SQL_NG	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE	'検索データ無し
		agintError = 3
		exit function
	end select
	
	afGetMeisai = true
	
end function

Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/12/12 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim apFlg
%>
<body OnLoad="CommandRedrawOK();">
	<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<!--ボタン・件数部-->
	<table width="100%" ALIGN="center" BORDER="0" CELLSPACING="0" CELLPADDING="0">
		<tr><td>
		<table width="300px" BORDER="1" CELLSPACING="1" CELLPADDING="1" ALIGN="center" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<tr height="21px" >			
				<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" width="200px" rowspan="2">
					<font color="white">発注分類名</font></td>
				<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px">
					<font color="white">設定</font></td>	</tr>	
			<tr height="21px">
				<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_TITLE %>">
					<font color="white">有無</font></td>
			<%for xIdx = 0 to ubound(agstrData,2)%>
				<tr height="21px">
					<!--発注分類名-->
					<td NOWRAP ALIGN="left" bgcolor="<% = MASTER_TABLE_FIELD %>">
					<%IF agstrData(0,xIdx) = 0 then%>(業態)<%end if%><%=agstrData(2,xIdx)%></td>
					<!--有無-->
					<td NOWRAP ALIGN="center" bgcolor="<% = MASTER_TABLE_FIELD %>" height="21px">
						<%if agstrData(3,xIdx) = "1" then%>
							<input type="checkbox" name="check<%=xIdx%>" checked>
						<%else%>
							<input type="checkbox" name="check<%=xIdx%>">
						<%end if%>
					</td>
				<input type="hidden" name="hidFlg<%=xIdx%>" value="<%=agstrData(0,xIdx)%>">
				<input type="hidden" name="hidHaccyuCD<%=xIdx%>" value="<%=agstrData(1,xIdx)%>">
			<%next%>
		</table></td></tr>
	</table>
	<input type="hidden" name="hidPhase" value="1">
	<input type="hidden" name="hidCnt" value="<%=xIdx%>">
	<input type="hidden" name="selTenpoList" value="<%=agintTenpoCD%>">
	<input type="hidden" name="selBumonList" value="<%=agintBumonCD%>">
	</form>
	</center>
	
</body>
</html>
<%
end sub

Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/04/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "更新が終了しました"
	case 2
		apstrMsg = "更新に失敗しました"
	case 3
		apstrMsg = "検索データがありません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
	%>
	
	<body onload="CommandRedrawNone();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				</center></td></tr>
		</table>
	</body>
	</html>
	<% 

End sub
%>

