<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<%
'************************************************************************
'*  ファイル名　  : copy.asp
'*  版数　　　　　: 003
'*  機能概要　　　: 複写画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
%>
<html>
<head><meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft FrontPage 4.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>
<%
'変数宣言
Dim agstrDataTbl()		'店舗or業態保存配列
Dim agintDataCnt		'店舗or業態保存配列・件数
Dim agstrUserId			'ﾕｰｻﾞID
Dim aglngKigyoCd		'企業CD
Dim agintPhase			'フェイズ（0:検索,1:改ページ,2:選択分 3:未選択分 9:全件 99:更新）
Dim agintJyouken		'検索条件

	'セッションチェック
	if cfSessionChk then 	
		'DB接続
		if (cfConnectDatabase()) then
			call asMain()
			'DB切断
			call cfCloseDatabase
		end if
	end if

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId  = Session("LogonID")
	agintJyouken = Request("hidJoken")
	
	if Request("hidPhase")="9" then
		if Not(afCopy()) then exit sub
		call asDisplayMsg(9)
	else
		if cstr(agintJyouken)="1" then 		
			'店舗データ取得
			if Not (afGetTenpo()) then
				exit sub
			end if
		else
			'業態データ取得
			if Not (afGetGyotai()) then
				exit sub
			end if
		end if
			
		'HTML作成
		call asMakeHTML
	end if
	
End Sub
%>


<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetTenpo= false
	
		'店舗マスタ取得
		xSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 店舗CD"

	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(1)
		exit function
	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetGyotai()
'************************************************************************
'*  関数名　　: afGetGyotai() 
'*  版数　　　: 001
'*  機能概要　: 業態データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql 

	afGetGyotai= false
	
		'業態マスタからデータ取得
		xSql = "SELECT 業態CD,業態名称 " _
			 & "FROM M_業態 " _
			 & "WHERE 企業CD = " & aglngKigyoCd & " " _
			 & "ORDER BY 業態CD"

	select case cfMkArraySearchData(xSql,agintDataCnt,agstrDataTbl,false)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	
	afGetGyotai= true
	
End function
%>


<%
function afCopy()
'************************************************************************
'*  関数名　　: afCopy()
'*  版数　　　: 001
'*  機能概要　: 複写処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xSql	'SQL

	afCopy=false	'戻値初期化

	xSql = " DELETE FROM M_使用食材選択 "
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd
	xSql = xSql & "   AND KeyCD=" & Request("selToCd")
	xSql = xSql & "   AND 区分=" & agintJyouken
	if not(cfExecSql(xSql)) then
		call asDisplayMsg(99)
		exit function
	end if
	
	xSql = " INSERT INTO M_使用食材選択 ("
	xSql = xSql & " 企業CD,KeyCD,区分,企業食材CD,ﾕｰｻﾞID,更新日付)"
	xSql = xSql & " SELECT 企業CD," & Request("selToCd") & ",区分,企業食材CD"
	xSql = xSql & " ,'" & agstrUserId & "','" & Format(now,"yyyy/mm/dd") & " " & Format(now,"hh:nn:ss") & "'"
	xSql = xSql & " FROM M_使用食材選択"
	xSql = xSql & " WHERE 企業CD=" & aglngKigyoCd 
	xSql = xSql & "   AND KeyCD=" & Request("selFromCd")
	xSql = xSql & "   AND 区分=" & agintJyouken 
	if not(cfExecSql(xSql)) then
		call asDisplayMsg(99)
		exit function
	end if
	
	afCopy=true	'戻値設定
	
end function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: 企業側起動時HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xIdx
Dim xStrNm

	if cstr(agintJyouken)="1" then 	
		xStrNm="店舗"
	else
		xStrNm="業態"
	end if	
%>
<!--HTML本文開始-->
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

function ajChkCopy()
{
	if (frmCopy.selFromCd.value==frmCopy.selToCd.value){
		alert("同一<%=xStrNm%>への複写はできません")
		return false;}
	frmCopy.submit();
}

//-->
</script>

<body>

	<form action="copy.asp" method="POST" name="frmCopy" target="_self" onsubmit="return false">
	<table height="100%" width="100%" align="center">
		<tr><td>
		<!--検索条件-->
		<table WIDTH="280px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">複写元</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<select name="selFromCd" style="WIDTH: 220px">
					<%call csMakeList(agstrDataTbl,0,1,null,false,agintDataCnt)%>
				</select></td>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="60px" height="10px" nowrap>
				<font color="white">複写先</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>" height="10px" nowrap colspan="2">
				<select name="selToCd" style="WIDTH: 220px">
					<%call csMakeList(agstrDataTbl,0,1,null,false,agintDataCnt)%>
				</select>
<td>
				<input type="button" name="btnCopy" value="複写" onclick="ajChkCopy();"></td>		
				<input type="hidden" name="hidJoken" value="<%=agintJyouken%>">
				<input type="hidden" name="hidPhase" value="9"></td></tr></table>
	</form>
		</td>
		</tr>
		</table>	
		
</body>
</html>
<%

End Sub
%>


<%
Sub asDisplayMsg(pMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2004/01/23 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim xMsg

	select case pMsgCd
	case "1"
		xMsg="店舗マスタに必要なデータが存在しませんでした"
	case "2"
		xMsg="業態マスタに必要なデータが存在しませんでした"
	case "9"
		xMsg = "更新が終了しました"
	case "99"
		xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select	
	
%>
	
<body>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">
			<center>
			<font color="red"><strong><%=xMsg%></strong></font>
			</center></td></tr>
	</table>
</body>
</html>
<% 

End sub
%>


