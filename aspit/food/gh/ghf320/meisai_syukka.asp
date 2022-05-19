<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<!--#INCLUDE FILE="ghf320common.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<%
'************************************************************************
'*  ファイル名	: meisai_syukka.asp
'*  更新履歴	: 001
'*  機能概要	: 出荷明細画面
'*  備考		:
'*  更新履歴	: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'*              : Rev 22.5.11 【保守対応】V2A9-374_卸在庫の画面遷移について(help-7811)  by 川上
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = ZAIKO_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
</head>

<%
Dim agstrSessionID				'ｾｯｼｮﾝID
Dim agstrUserID					'ﾕｰｻﾞｰID
Dim agstrDateTime				'作成日時
Dim agstrPrcID					'プログラムID
Dim aglngLoginKigyoCd			'ログイン企業コード
Dim aglngLoginTenpoEigyosyoCd	'ログイン店舗営業所コード

'初期明細画面の引継ぎ項目
Dim aglngSiiresakiCd			'仕入先コード
Dim aglngEigyosyoCd				'営業所コード
Dim aglngKigyoCd				'企業コード
Dim agstrSyokuzaiCd				'食材コード
Dim aglngIrisu					'入数
Dim aglngZaikoTani				'在庫管理単位
'入出庫明細画面の引継ぎ項目
Dim agstrLotNo					'選択ﾛｯﾄ番号
Dim agstrNyusyukkobi			'選択入出庫日
Dim agstrSyomikigen				'選択賞味期限
'出荷明細検索画面の引継ぎ項目
Dim agstrSyukkabiFrom			'出荷期間From
Dim agstrSyukkabiTo				'出荷期間To

Dim agvalSyukkaDataTbl()		'対象出荷ﾃﾞｰﾀ
Dim agintSyukkaDataCnt			'ﾃﾞｰﾀ件数
Dim agintResultFlg				'検索結果フラグ
Dim agintError					'エラーコード

	Call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする  by 土井
'************************************************************************
Dim bRun
Dim xKansiTime

	bRun = false
	
	'セッションチェック
	if not cfSessionChk then exit sub

	agstrPrcID = Session("PROCID")
	agstrSessionID = Session.SessionID
	agstrUserID	= Session("LogonID")
	aglngLoginKigyoCd = Session("wk_ComCD")	
	aglngLoginTenpoEigyosyoCd   = Session("Wk_BrcCd")
		
	'各変数に検索画面の選択値をセット	
	Call asSetRequestData()

	'データベース接続
	If Not cfConnectDatabase Then
		Exit Sub
	End If

	'Satus表示
	apcntStatus=20
	Call csSetPGSTATUS_H()

	xKansiTime = cfSetDateTime()
	'操作監視履歴(検索開始)
	If PG_KANSHI="ON" Then
		Call cfSrchWriteLog(false, xKansiTime)
		bRun = true
	End If

	'Satus表示
	Call csSetPGSTATUS_Bar(1)

	'ワークテーブル作成
	If Not afCreateWorkTbl() Then
		'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'操作監視履歴(検索終了)
	If bRun = true and PG_KANSHI="ON" Then
		Call cfSrchWriteEndLog(false, xKansiTime)
	End If
	
	'Satus表示
	Call csSetPGSTATUS_Bar(2)

	'データ取得
	If Not afGetData() Then
	    'データベース接続解除
		Call cfCloseDatabase
		Exit Sub
	End If
	
	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()

	'HTML表示
	Call asEditHTML
	Call asEditHTML2

    'データベース接続解除
	Call cfCloseDatabase

End Sub
%>	

<%
Sub asSetRequestData()
'************************************************************************
'*  関数名　　: sub asSetRequestData() 
'*  版数　　　: 001
'*  機能概要　: 検索時のリクエスト値セット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************

	'各変数に検索画面の選択値をセット
	agstrDateTime		= Request("hidSessionDateTime")
	aglngSiiresakiCd	= Request("hidSiiresakiCd")
	aglngEigyosyoCd		= Request("hidEigyosyoCd")
	aglngKigyoCd		= Request("hidKigyoCd")
	'※企業ﾛｸﾞｲﾝ時、ﾃﾞｰﾀ取得用企業CDはﾛｸﾞｲﾝ企業CDをｾｯﾄ※
	If Cstr(SESSION("wk_ComType")) <> CON_SIIRE Then
		aglngKigyoCd = Session("wk_ComCD")
	End If

	agstrSyokuzaiCd		= Request("hidSyokuzaiCd")
	aglngIrisu			= Request("hidIrisu")
	aglngZaikoTani		= Request("hidZaikoTani")
	if Request("hidKeiFlg") = "0" then
		'明細選択時
		agstrLotNo = Request("hidLotNo")
		agstrNyusyukkobi = Request("hidNyusyukkobi")
		agstrSyomikigen = Request("hidSyomikigen")
	else
		'計選択時
		agstrLotNo = "－"
		agstrNyusyukkobi = "－"
		agstrSyomikigen = Request("hidSyomikigen")
	end if
	if Request("selYear_From3") = "" then
		agstrSyukkabiFrom = "0000/00/00"
	else
		agstrSyukkabiFrom = Request("selYear_From3") & "/" & right("0" & Request("selMonth_From3"),2)& "/" & right("0" & Request("selDay_From3"),2)
	end if
	if Request("selYear_To3") = "" then
		agstrSyukkabiTo = "9999/99/99"
	else
		agstrSyukkabiTo = Request("selYear_To3") & "/" & right("0" & Request("selMonth_To3"),2)& "/" & right("0" & Request("selDay_To3"),2)
	end if

End Sub
%>

<%
Function afCreateWorkTbl()
'************************************************************************
'*  関数名　　: function afCreateWorkTbl() 
'*  版数　　　: 001
'*  機能概要　: ワークテーブル作成処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSql			'SQL文
Dim xResult			'結果
Dim aplngRecCnt		'件数
Dim xTblName		'処理対象テーブル名
Dim i

	afCreateWorkTbl = False
	
on error resume next

	'ワークテーブル削除
	xTblName = "WH_卸在庫照会_出荷引当明細"
	if not afDeleteWorkTbl(xTblName) then exit function
	
	'対象出荷引当情報を取得しワークに登録
	'SQL生成
	xSql = afInsertSyukkaHikiateWorkSql()
	'SQL実行
	objConn.execute xSql, aplngRecCnt
	if err.number <> 0 then
		call csOutputLogTxt(err.number, "afCreateWorkTbl(meisai_syukka.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
		Call asDisplayMsg(99)
		exit function
	end if
	
	afCreateWorkTbl = True
	
End Function
%>

<%
Function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: ワークデータ取得処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　: 
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSql	'SQL文
	
	afGetData = False
			   
	'SQL生成
	xSql = afSelectSyukkaHikiateWorkSql()
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xSql, agintSyukkaDataCnt, agvalSyukkaDataTbl, false)
	select case agintResultFlg
		case SQL_NG
			Call csOutputLogTxt(Err.number, "afGetData(meisai_syukka.asp):" & Err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			Call asDisplayMsg(99)
			exit function
		case SQL_DATA_NONE
			Call asDisplayMsg(1)
			exit function
		case SQL_SUCCESS
	end select
	
	afGetData = True
	
End Function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xShoumiKigen

	If Cstr(Trim(Request("hidSyomikigen"))) = "9999/99/99" Then
		xShoumiKigen = ""
	Else
		xShoumiKigen = Request("hidSyomikigen")
	End If
%>
<body onload="" onunload="">
<center>
<!--前画面選択情報表示-->
<table style="width:970px"><tr><td>
<table align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
<tr height="22px">
	<td nowrap style="width:250px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">営業所名称</font></td>
	<td nowrap style="width:130px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材コード</font></td>
	<td nowrap style="width:440px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">食材名称</font></td>
	<td nowrap style="width:200px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">規格</font></td>
</tr>
<tr height="22px">
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidEigyosyoNm")%></td>	
<%	if cstr(SESSION("wk_ComType")) = CON_SIIRE then	%>
	<td align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidSyokuzaiCd")%></td>	
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidSyokuzaiNm")%></td>	
<%	else	%>
	<td align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKigyoSyokuzaiCd")%></td>
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKigyoSyokuzaiNm")%></td>
<%	end if	%>
	<td align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidKikaku")%></td>	
</tr>
</table>
<table align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
<tr height="22px">
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">理論在庫数</font></td>
	<td nowrap style="width:150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">ロット番号</font></td>
	<td nowrap style="width:70px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入出庫日</font></td>
	<td nowrap style="width:70px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">賞味期限</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫数</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫予定数</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入庫未確定数</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫確定数</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫予定数</font></td>
	<td nowrap style="width:50px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">単位</font></td>
	<td nowrap style="width:90px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">入出庫区分</font></td>
</tr>
<tr height="22px">
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidRironZaikoSu"),3,true,false,true)%></td>	
	<td align="center" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidLotNo")%></td>
	<td align="center" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidNyusyukkobi")%></td>	
	<td align="center" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=xShoumiKigen%></td>	
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidNyukoSu"),3,true,false,true)%></td>	
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidNyukoYoteiSu"),3,true,false,true)%></td>
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidMikakuteiSu"),3,true,false,true)%></td>
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidSyukkoSu"),3,true,false,true)%></td>	
	<td align="right"  bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=formatnumber(Request("hidSyukkoYoteiSu"),3,true,false,true)%></td>	
	<td align="center" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidTani")%></td>	
	<td align="center" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;<%=Request("hidNSKubun")%></td>	
</tr>
</table>
</td></tr></table>
<hr>
<br>
<%
End Sub
%>

<%
Sub asEditHTML2()
'************************************************************************
'*  関数名　　: Sub asEditHTML2() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim xSyukkoSu
Dim xSyukkoYoteiSu
Dim xIdx

'HTML作成
%>
<!--入出庫明細情報表示-->
<div align="center" style="height:100%;overflow-y:auto;">
<table border="0" cellspacing="0" cellpadding="0">
<tr><td align="right">※出庫数量に帳残調整数量は加味されません</td></tr>
<tr><td>
<table align="center" border="1" cellspacing="1" cellpadding="2" bordercolor="<%=ZAIKO_TABLE_BORDERCOLOR%>" bordercolordark="<%=ZAIKO_TABLE_BORDERCOLORDARK%>" bordercolorlight="<%=ZAIKO_TABLE_BORDERCOLORLIGHT%>">
<tr height="22px">
	<td nowrap width="80px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">企業コード</font></td>
	<td nowrap width="150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">企業名称</font></td>
	<td nowrap width="80px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">店舗コード</font></td>
	<td nowrap width="150px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">店舗名称</font></td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫日</font></td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫確定数</font></td>
	<td nowrap width="100px" align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">出庫予定数</font></td>
	<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_TABLE_TITLE%>"><font color="white">単位</font></td>
<%
'計の各値をリセット
xSyukkoSu = 0
xSyukkoYoteiSu = 0
'件数分ループ
for xIdx = 0 to ubound(agvalSyukkaDataTbl,2)
	'計表示用
	xSyukkoSu = xSyukkoSu + agvalSyukkaDataTbl(5, xIdx)
	xSyukkoYoteiSu = xSyukkoYoteiSu + agvalSyukkaDataTbl(6, xIdx)
%>

<tr height="22px">
	<td nowrap width="80px"  align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=agvalSyukkaDataTbl(0, xIdx)%></td>
	<td nowrap width="150px" align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=agvalSyukkaDataTbl(1, xIdx)%></td>
	<%	if agvalSyukkaDataTbl(2, xIdx) = "0" then	%>
	<td nowrap width="80px"  align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">－</td>
	<%	else	%>
	<td nowrap width="80px"  align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=agvalSyukkaDataTbl(2, xIdx)%></td>
	<%	end if	%>
	<td nowrap width="150px" align="left"  bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=agvalSyukkaDataTbl(3, xIdx)%></td>
	<td nowrap width="100px" align="center"bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=agvalSyukkaDataTbl(4, xIdx)%></td>
	<%	if agvalSyukkaDataTbl(5, xIdx) = "0" then	%>
	<td nowrap width="100px" align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;</td>
	<%	else	%>
	<td nowrap width="100px" align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=formatnumber(agvalSyukkaDataTbl(5, xIdx),3,true,false,true)%></td>
	<%	end if	%>
	<%	if agvalSyukkaDataTbl(6, xIdx) = "0" then	%>
	<td nowrap width="100px" align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>">&nbsp;</td>
	<%	else	%>
	<td nowrap width="100px" align="right" bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=formatnumber(agvalSyukkaDataTbl(6, xIdx),3,true,false,true)%></td>
	<%	end if	%>
	<td nowrap width="50px"  align="center"bgcolor="<%=ZAIKO_TABLE_FIELD%>"><%=Request("hidTani")%></td>
</tr>
<%
next
%>
<tr height="22px">
	<td nowrap width="460px" align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>" colspan="5">計</font></td>
	<td nowrap width="100px" align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xSyukkoSu,3,true,false,true)%></td>
	<td nowrap width="100px" align="right"  bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=formatnumber(xSyukkoYoteiSu,3,true,false,true)%></td>
	<td nowrap width="50px"  align="center" bgcolor="<%=ZAIKO_KEI_FIELD%>"><%=Request("hidTani")%></td>
</tr>
</table>
</td></tr>
</table>
</div>
</td></tr>
</table>
</center>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgModoru.removeAttribute("disabled");
	parent.fraCommand.document.imgModoru.src="../images/playback.gif";
//-->
</script>

<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名    : asDisplayMsg()
'*  版数      : 001
'*  機能概要  : メッセージ表示HTML文作成
'*  引数      : apintMsgCd:メッセージCD
'*  戻り値    : 無し
'*  備考      :
'*  更新履歴　: 2010/10/05 Rev 10.10.5 版数を001とする by 土井
'************************************************************************
Dim apstrMsg
	
	select case apintMsgCd
		case 1
			apstrMsg = "検索データはありませんでした"
		case 10
			apstrMsg = "ユーザによりデータが削除されています<br>検索をやり直してください"
		case 99
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
		case 999
			apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select

	'Satus表示
	Call csSetPGSTATUS_F()
	Call csClsPGSTATUS()
	
	call asEditHTML

%>
<!-- HTML作成 -->
	<table width="100%" height="80%">
	<tr align="center" ><td align=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr>
	</table>
</body>
</html>

<script language="javascript">
<!--
	parent.fraCommand.document.imgKensaku.removeAttribute("disabled");
	parent.fraCommand.document.imgKensaku.src="../images/kensakukaishi.gif";
	parent.fraCommand.document.imgModoru.removeAttribute("disabled");
	parent.fraCommand.document.imgModoru.src="../images/playback.gif";
//-->
</script>

<%
End Sub
%>
