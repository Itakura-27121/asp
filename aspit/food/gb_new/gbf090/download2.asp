<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="downcommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : download2.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀﾞｳｳﾝﾛｰﾄﾞ
'*  備考　　　　　:
'*  更新履歴　　　: 2001/10/22 Ver 001 版数を001とする  by 山村
'*                : Rev 16.4.5 No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 佐藤
'************************************************************************
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = WORK_STYLESHEET %>">
	</head>
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
	
<%	
	Dim agstrField()		'ﾀﾞｳｳﾝﾛｰﾄﾞ項目
	Dim agstrHead()			'ﾀﾞｳﾝﾛｰﾄﾞﾍｯﾀﾞ
	Dim aglngKigyoCd		'ﾛｸﾞｲﾝ企業
	Dim agstrToday			'本日度
	Dim	agstrMonth			'今月度
	Dim agstrChgTime		'日付切替時間
	
	Dim agstrShimeDay		'勤怠締日
	Dim agintGetudoFlg		'月度ﾌﾗｸﾞ
	
	Dim agstrLastShime		'締F締年月
	Dim agstrLastShime_Fr	'締F締日_From
	Dim agstrLastShime_To	'締F締日_To
	
	Dim agstrDisabled		'前月度ﾀﾞｳﾝﾛｰﾄﾞ可･不可

	'メイン
	call asMain
	
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("Wk_ComCD")
	agstrLastShime = Request("hidShimeM")
	
	if Request("hidDownLoad")="1" then

        'アクセスログの出力
        Call csWriteAccessLog("給与ダウンロード【勤怠データ】")

		if not(asGetData()) then exit sub
		'ダウンロード
		if not(afDownLoadSQL()) then exit sub

        'データ取得成功時アクセスログの出力
        Call csWriteAccessLogSuccess("給与ダウンロード【勤怠データ】")

		call asCsvDownLoad(agstrHead,agstrField,"B_KINTAI",false)
	else
		if not(asGetShimeF()) then exit sub
	end if
	
	call asEditHTML		'表示

end sub
%>

<%
sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML 
'*  版数　　　: 001
'*  機能概要　: HTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrZengetu

	apstrZengetu = format(dateadd("m",-1,agstrLastShime),"yyyy/mm")
%>
<body>
	<table WIDTH="200px" ALIGN="center" BORDER="3" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px" align="center">
		<td width="100%" align="center" bgcolor="MediumBlue">&nbsp;
			<font color="white">勤怠データダウンロード</font></td></tr>
	</table>
	<table width="100%" height="300px"><tr><td>
		<form action="download2.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
		<table WIDTH="200px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		<tr height="25px" align="center">
			<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">&nbsp;
				<font color="white"><%=left(agstrLastShime,4) & "年" & right(agstrLastShime,2)%>月度</font></td>
			<td width="100px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="button" name="btnDown1" value="ダウンロード" onclick="frmDownLoad.hidShimeM.value='<%=agstrLastShime%>';frmDownLoad.submit();">
				</td></tr>
		</table><p>
		<table WIDTH="200px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
		<tr height="25px" align="center">
			<td width="100px" align="left" bgcolor="<% = WORK_TABLE_TITLE %>">&nbsp;
				<font color="white"><%=left(apstrZengetu,4) & "年" & right(apstrZengetu,2)%>月度</font></td>
			<td width="100px" align="center" bgcolor="<% = WORK_TABLE_FIELD %>">
				<input type="button" name="btnDown2" value="ダウンロード" onclick="frmDownLoad.hidShimeM.value='<%=apstrZengetu%>';frmDownLoad.submit();" <%=agstrDisabled%>>
				</td></tr>
		</table>
		<input type="hidden" name="hidDownLoad" value="1">
		<input type="hidden" name="hidShimeM">
		</form>
	</td></tr></table>
</body>
</html>
<%

End sub
%>

<%
function asGetShimeF() 
'************************************************************************
'*  関数名　　: Sub asGetShimeF()
'*  版数　　　: 001
'*  機能概要　: 締ファイル取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	asGetShimeF = false	'初期化

	agstrLastShime = ""
	xStr = "SELECT 締年月度PA FROM B_勤怠締F WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
		agstrLastShime = apstrTemp(0,0)		'締日
		if agstrLastShime<>"" then
			if not(asGetData()) then exit function
			if not(afGetKintaiF()) then exit function
		else
			call asDisplayMsg(1)
			exit function
		end if
		asGetShimeF = true	'戻値ｾｯﾄ
		exit function
	case else
		call asDisplayMsg(1)
		exit function
	end select
	
end function
%>

<%
function afGetKintaiF()
'************************************************************************
'*  関数名　　: Sub asGetData()
'*  版数　　　: 001
'*  機能概要　: 勤怠・応援データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp()
Dim apintTemp

	afGetKintaiF = false

	agstrDisabled=""
	
	xStr = "SELECT MIN(年月日) FROM (" & _
		   "SELECT 年月日 FROM B_勤怠F " & _
		   "INNER JOIN M_社員 ON B_勤怠F.企業CD = M_社員.企業CD AND B_勤怠F.社員CD = M_社員.社員CD " & _
		   "WHERE B_勤怠F.企業CD = " & aglngKigyoCd & " AND M_社員.社員区分 <> 0 " & _
		   "UNION " & _
		   "SELECT 年月日 FROM B_応援F " & _
		   "INNER JOIN M_社員 ON B_応援F.企業CD = M_社員.企業CD AND B_応援F.社員CD = M_社員.社員CD " & _
		   "WHERE B_応援F.企業CD = " & aglngKigyoCd & " AND M_社員.社員区分 <> 0 " & ") as データ " & _
		   "WHERE 年月日 < '" & agstrLastShime_Fr & "'" 

	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agstrDisabled = "disabled"
	case SQL_SUCCESS
		if isnull(apstrTemp(0,0)) then
			agstrDisabled = "disabled"
		end if
	end select

	afGetKintaiF = true
	   
end function
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData()
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/10/04 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrTemp()
Dim apintTemp
	
	asGetData = false	'初期化

	xStr = "SELECT 日付切替時刻,締日PA,月度ﾌﾗｸﾞPA FROM M_勤怠基本 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asDisplayMsg(2)
		exit function
	end select
	agstrShimeDay = apstrTemp(1,0)		'締日
	agintGetudoFlg = apstrTemp(2,0)		'月度ﾌﾗｸﾞ

	'締対象年月の開始日、終了日取得
    call csGetGetudoDate(agstrLastShime,agstrShimeDay,agintGetudoFlg,agstrLastShime_Fr,agstrLastShime_To)			

	asGetData = true	'戻値ｾｯﾄ
			
end function
%>

<%
function afDownLoadSQL
'************************************************************************
'*  関数名　　: afDownLoadSQL 
'*  版数　　　: 001
'*  機能概要　: ﾀﾞｳﾝﾛｰﾄﾞﾃﾞｰﾀ作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintTemp

	afDownLoadSQL = false
	
	xStr = "SELECT B_勤怠F.社員CD,B_勤怠F.店舗CD,年月日,勤務区分,出勤時間,退勤時間,休憩1開始時間,休憩1終了時間," & _
		   "休憩2開始時間,休憩2終了時間,休憩3開始時間,休憩3終了時間,B_勤怠F.更新日付 " & _
		   "FROM B_勤怠F INNER JOIN M_社員 ON B_勤怠F.企業CD=M_社員.企業CD AND B_勤怠F.社員CD=M_社員.社員CD " & _
		   "WHERE B_勤怠F.企業CD = " & aglngKigyoCd & " " & _
		   "AND 社員区分 <> 0 " & _
		   "AND 年月日 BETWEEN '" & agstrLastShime_Fr & "' AND '" & agstrLastShime_To & "'"
	select case cfMkArraySearchData(xStr,apintTemp,agstrField,true)
	case SQL_NG	'ﾃﾞｰﾀ取得失敗
		call asDisplayMsg(99)
	case SQL_DATA_DEL,SQL_DATA_NONE	'ﾃﾞｰﾀ無し
		call asDisplayMsg(3)
	case SQL_SUCCESS
		afDownLoadSQL = true
		redim preserve agstrHead(1,12)
			agstrHead(1,0)=1
			agstrHead(1,1)=1
			agstrHead(1,2)=0
			agstrHead(1,3)=1
			agstrHead(1,4)=0
			agstrHead(1,5)=0
			agstrHead(1,6)=0
			agstrHead(1,7)=0
			agstrHead(1,8)=0
			agstrHead(1,9)=0
			agstrHead(1,10)=0
			agstrHead(1,11)=0
			agstrHead(1,12)=0
	end select

				
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/10/22 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
Dim apintIdx

	select case cint(apintMsgCd)
	case 1
		apstrMsg = "対象データはありませんでした"
	case 2
		apstrMsg = "勤怠基本マスタが設定されていません"
	case 3
		apstrMsg = "対象データはありませんでした"
	case 99
		apstrMsg = "データベースエラー<br>(管理者に問い合わせてください)"
	end select
	
%>
<body>
	<table WIDTH="200px" ALIGN="center" BORDER="3" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
	<tr height="25px" align="center">
		<td width="100%" align="center" bgcolor="MediumBlue">&nbsp;
			<font color="white">勤怠データダウンロード</font></td></tr>
	</table>
	<table width="100%" height="90%">
	<tr><td align="center" valign="center">
		<strong><font color="red"><%=apstrMsg%></font></strong>
	<form action="download2.asp" method="POST" name="frmDownLoad" target="_self" onsubmit="return false">
<%  if cint(apintMsgCd)=3 then %> 
		<input type="button" name="btnSubmit" value="再検索" onclick="submit();">
<%	end if	%>
	</td></tr>
	</form></table>
</body>
</html><%
	
end sub
%>

