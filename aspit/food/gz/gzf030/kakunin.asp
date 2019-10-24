<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kakunin.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 企業・店舗別ファイル配置処理内容を確認
'*  備考　　　　　:
'*  更新履歴　	 : 2003/04/04 Ver 001 版数を001とする  by toho大森
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>

<%
	Dim agstrButtonname		'フォームボタン名(value)

	Dim agstrKTFPathData()	'検索結果データ(配置パス用)
	Dim aglngKTFPathCnt		'検索データ総数(配置パス用)
	Dim agstrKTFileData()	'検索結果データ(配置用)
	Dim aglngKTFileCnt		'検索データ総数(配置用)

	Dim agblnResultFlg      '検索結果フラグ
	Dim apintKigyo_From		'検索条件(FROM)
	Dim apintKigyo_To		'検索条件(TO)
	Dim apstrKigyo_Nm		'検索条件(名称)

	Dim apintKigyo_CD		'企業CD
	Dim apintTenpo_CD		'店舗CD
	Dim apintFile_CD		'配置ファイルCD

	'メイン
	call asMain
	
Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub

	'検索条件設定
	if Request("txtFrom")="" then
		apintKigyo_From = 0
	else
		apintKigyo_From = clng(Request("txtFrom"))
	end if

	if Request("txtTo")="" then
		apintKigyo_To = 99999999
	else
		apintKigyo_To = clng(Request("txtTo"))
	end if
	
	if Request("txtKana")="" then
		apstrKigyo_Nm = ""
	else
		apstrKigyo_Nm = Request("txtKana")
	end if
	
	if Request("selFilCD")="" then
		apintFile_CD = "NOSELECT"
	else
		apintFile_CD= Request("selFilCD")
	end if
%>
		<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" width="100%">
		<tr><td NOWRAP align="center">
		<form action="body.asp" method="post" name="frmHaichi" target="fraBody">
<%
	Select case Request("hidPhase")
	case 1
		'対象企業・店舗CDを受取る
		apintKigyo_CD = Request("hidKigyo")	'企業CD
		apintTenpo_CD = Request("hidTenpo")	'店舗CD
		if apintTenpo_CD = "NOSELECT" then
			apintTenpo_CD = "0"
		end if

		'配置実行確認表示
		%>
		<p><center><font color="red"><strong>以下の内容で配置実行します。宜しいですか？</strong></font></center>
		<%
		agstrButtonname = "ファイル配置実行"
		call asEdithtml
	End select
End sub
%>

<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 確認時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/04/07 Ver 001 版数を001とする  by toho大森
'************************************************************************

	Dim apintIndx			'ループ用カウンタ
	
	'配信ファイルの配信先・取得元パス取得-----------------------------------------------
	xStr = "SELECT 配信FILE保存先PATH,配信FILE取得元PATH "
	xStr = xStr & "FROM Z_店舗管理CONTROLM "

	'検索データの取得－DB接続・切断あり
	agblnResultFlg = cfMkArraySearchData(xStr,aglngKTFPathCnt,agstrKTFPathData,true)
	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asDisplayMsg(10)
		exit sub
	'DBエラー時の処理
	case SQL_NG
		call asDisplayMsg(9)		
		exit sub
	end select   

	'データ格納確認－NULL及び空白の場合はエラー
	if trim(agstrKTFPathData(0,0)) = "" or isnull(agstrKTFPathData(0,0)) or _ 
	   trim(agstrKTFPathData(1,0)) = "" or isnull(agstrKTFPathData(1,0)) then
		call asDisplayMsg(10)
		exit sub
	end if
	'--------------------------------------------------------------------------------

	'配信ファイル名・対象企業／店舗情報の取得-------------------------------------------
	xStr = "SELECT "
	xStr = xStr & "M_店舗.企業CD, "
	xStr = xStr & "M_店舗.店舗CD, "
	xStr = xStr & "(SELECT 配信FILE保存先PATH FROM Z_店舗管理CONTROLM)+convert(varchar,M_店舗.企業CD)+'\' AS 配置企業ﾊﾟｽ, "
	xStr = xStr & "(SELECT 配信FILE保存先PATH FROM Z_店舗管理CONTROLM)+convert(varchar,M_店舗.企業CD)+'\' "
	xStr = xStr & "  +convert(varchar,M_店舗.店舗CD)+'\' AS 配置店舗ﾊﾟｽ, "
	xStr = xStr & "(SELECT 配信FILE保存先PATH FROM Z_店舗管理CONTROLM)+convert(varchar,M_店舗.企業CD)+'\' "
	xStr = xStr & "  +convert(varchar,M_店舗.店舗CD)+'\aspit.cab' AS 配置ﾌﾙﾊﾟｽ, "

	'店舗毎の配置ファイル名が取得できない場合、企業全体共通の配置ファイル名を取得する
	xStr = xStr & "CASE WHEN (aa.配置ﾌｧｲﾙ名称='' OR aa.配置ﾌｧｲﾙ名称 IS NULL) "
	xStr = xStr & "     THEN (SELECT 配信FILE取得元PATH FROM Z_店舗管理CONTROLM)+bb.配置ﾌｧｲﾙ名称 "
	xStr = xStr & "     ELSE (SELECT 配信FILE取得元PATH FROM Z_店舗管理CONTROLM)+aa.配置ﾌｧｲﾙ名称 "
	xStr = xStr & "     END AS 取得ﾌﾙﾊﾟｽ, "
	xStr = xStr & "cc.企業名称, "
	xStr = xStr & "M_店舗.店舗名称, "
	xStr = xStr & "CASE WHEN (aa.配置ﾌｧｲﾙCD IS NULL) "
	xStr = xStr & "     THEN bb.配置ﾌｧｲﾙCD ELSE aa.配置ﾌｧｲﾙCD END as 配置ﾌｧｲﾙCD, "
	xStr = xStr & "CASE WHEN (aa.配置ﾌｧｲﾙ名称='' OR aa.配置ﾌｧｲﾙ名称 IS NULL) "
	xStr = xStr & "     THEN bb.配置ﾌｧｲﾙ名称 ELSE aa.配置ﾌｧｲﾙ名称 END as 配置ﾌｧｲﾙ名称, "
	xStr = xStr & "CASE WHEN (aa.配置ﾌｧｲﾙ概要='' OR aa.配置ﾌｧｲﾙ概要 IS NULL) "
	xStr = xStr & "     THEN bb.配置ﾌｧｲﾙ概要 ELSE aa.配置ﾌｧｲﾙ概要 END as 配置ﾌｧｲﾙ概要 "

	xStr = xStr & "FROM M_店舗 "
	xStr = xStr & "  LEFT JOIN VM_企業店舗別配置ﾌｧｲﾙ情報 AS aa ON "
	xStr = xStr & "    M_店舗.企業CD = aa.企業CD AND "
	xStr = xStr & "    M_店舗.店舗CD = aa.店舗CD "
	if apintFile_CD <> "NOSELECT" then
		xStr = xStr & "AND aa.配置ﾌｧｲﾙCD = " & apintFile_CD & " "
	end if

	xStr = xStr & "  LEFT JOIN VM_企業店舗別配置ﾌｧｲﾙ情報 AS bb ON "
	xStr = xStr & "    M_店舗.企業CD = bb.企業CD AND "
	xStr = xStr & "    bb.店舗CD = 0 "
	if apintFile_CD <> "NOSELECT" then
		xStr = xStr & "AND bb.配置ﾌｧｲﾙCD = " & apintFile_CD & " "
	end if

	xStr = xStr & "  LEFT JOIN M_企業 AS cc ON "
	xStr = xStr & "    M_店舗.企業CD = cc.企業CD "

	'本部は対象外
	xStr = xStr & "WHERE M_店舗.店舗区分 <> 1 "

	if apintFile_CD <> "NOSELECT" then
		xStr = xStr & "AND M_店舗.店舗CD NOT IN ( "
		xStr = xStr & "       SELECT 店舗CD FROM VM_企業店舗別配置ﾌｧｲﾙ情報 "
		xStr = xStr & "       WHERE 店舗CD <> 0 "
		xStr = xStr & "       AND 配置ﾌｧｲﾙCD <> " & apintFile_CD & " "
		xStr = xStr & "       AND 企業CD= M_店舗.企業CD) "
	end if

	xStr = xStr & "AND M_店舗.企業CD = " & apintKigyo_CD & " "		'リクエストパラメータ：企業CD
	if apintTenpo_CD <> "0" then	'選択なしの場合は当該企業全件を抽出
		xStr = xStr & "AND M_店舗.店舗CD = " & Right(apintTenpo_CD,4) & " "	'リクエストパラメータ：店舗CD
	end if

	xStr = xStr & "ORDER BY M_店舗.企業CD,M_店舗.店舗CD "

	'検索データの取得－DB接続・切断あり
	agblnResultFlg = cfMkArraySearchData(xStr,aglngKTFileCnt,agstrKTFileData,true)
	'Response.Write "<TABLE width=550px>" & xStr & "</TABLE><BR>"
	'Response.Write "apintFile_CD=" & apintFile_CD & "<BR>"
	'Response.Write agblnResultFlg & "<BR>"
	'Response.end
	select case agblnResultFlg
	'データ無し処理
	case SQL_DATA_NONE
		call asDisplayMsg(13)
		exit sub
	'他ユーザからのデータ削除時の処理
	case SQL_DATA_DEL
		call asDisplayMsg(14)
		exit sub
	'DBエラー時の処理
	case SQL_NG
		call asDisplayMsg(9)		
		exit sub
	end select
	'--------------------------------------------------------------------------------

	'HTML作成
	%>
		<table ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = PURCHASE_TABLE_BORDERCOLOR %>" bordercolordark="<% = PURCHASE_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>">
		<tr>
		    <td align=center colspan=2 noWrap width="270px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">企業</font></td>
			<td align=center colspan=2 noWrap width="240px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">店舗</font></td>
			<td align=center colspan=2 noWrap width="300px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">配置ファイル</font></td>
		</tr>
		<tr>
		    <td noWrap align=center width="70px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td noWrap align=center width="200px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td noWrap align=center width="40px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">コード</font></td>
			<td noWrap align=center width="200px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">名称</font></td>
			<td noWrap align=center width="150px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">概要</font></td>
			<td noWrap align=center width="150px" bgcolor="<% = PURCHASE_TABLE_TITLE %>">
				<font color="white">名称</font></td>
		</tr>

<%
		'表作成処理-----------------------------------------------------------------------
		apintIndx = 0
		'最終レコードまでFETCH
		Do until apintIndx > ubound(agstrKTFileData,2)
			if trim(agstrKTFileData(8,apintIndx)) = "" or isnull(agstrKTFileData(8,apintIndx)) then
				'配置ファイルコードがNULL及び空白の場合は店舗CD = 0のデータ未存在。
				'つまり配置ファイル情報が存在しない事となる為、表作成を(配置実行も)行わない。
			else
				'配置ファイルコードが格納されている場合はデータ存在となるので表作成を(配置実行も)行う。
%>
			<tr>
				<td noWrap width="70px" align=right height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(0,apintIndx) %></label>
				<td noWrap width="200px" height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(6,apintIndx) %></label>
				<td noWrap width="40px" align=right height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(1,apintIndx) %></label>
				<td noWrap width="200px" height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(7,apintIndx) %></label>
				<td noWrap width="150px" height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(10,apintIndx) %></label>
				<td noWrap width="150px" height="25px" bgcolor="<% = PURCHASE_TABLE_FIELD %>">
					&nbsp;<label><% = agstrKTFileData(9,apintIndx) %></label>
			</tr>
<%
			end if
			'カウンタのインクリメント
			apintIndx = apintIndx + 1
		loop
		'--------------------------------------------------------------------------------
%>
		</table>
		<p>
		<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
		<tr>
			<td align="center">
				<input type="button" value="<% = agstrButtonname %>" 
				 style="HEIGHT: 25px; WIDTH: 110px" id="button1" name="button1"
				 onclick="frmHaichi.submit();" ></td>
			<td align="center">
				<% 'フェーズを0(企業・店舗選択)にしてPOST %>
				<input type="button" value="企業・店舗(入力条件検索)へ戻る" 
				 style="HEIGHT: 25px; WIDTH: 200px" id="button2" name="button2" 
				 onclick="frmHaichi.hidPhase.value=0;frmHaichi.submit();"></td></tr>
		</table>
		<input type="hidden" name="hidPhase" value="<% = Request("hidPhase") %>">
		<input type="hidden" name="hidKigyo" value="<% = Request("hidKigyo") %>">
		<input type="hidden" name="hidTenpo" value="<% = Request("hidTenpo") %>">
		<input type="hidden" name="selFilCD" value="<% = Request("selFilCD") %>">
		<input type="hidden" name="txtFrom" value="<% = Request("txtFrom") %>">
		<input type="hidden" name="txtTo" value="<% = Request("txtTo") %>">
		<input type="hidden" name="txtKana" value="<% = Request("txtKana") %>">
	</form></td></tr>
	</table>
	</body>
	</html>
<%
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim apstrMsg

	select case apintMsgCd
	'呼出元処理：企業・店舗選択
	case 1
		apstrMsg = "検索データはありませんでした。"
	case 2
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 9
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	'呼出元処理：ファイル配置実行
	case 10
		apstrMsg = "ファイル取得元・配置先のパス情報がありません。<br>システム管理者にご連絡下さい。"
	case 13
		apstrMsg = "選択した企業・店舗のファイル配置データはありませんでした。"
	case 14
		apstrMsg = "選択した企業・店舗のファイル配置データがユーザにより削除されています。<br>配置実行をやり直してください。"
	end select	
	
	%>

	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
				<%
				'ファイル配置実行処理からのメッセージ表示の場合は、
				'企業・店舗選択状態へ遷移するボタンを表示する
				select case apintMsgCd
				case 10,11,12,13,14,20,29
				%>
				<% 'フェイズ0(企業・店舗選択) %>
				<form action="body.asp" method="post" name="frmSelect" target="fraBody" onsubmit="return false">
					<input type="hidden" name="hidPhase" value="0">
					<input type="hidden" name="txtFrom" value="<% =apintKigyo_From %>">
					<input type="hidden" name="txtTo" value="<% =apintKigyo_To %>">
					<input type="hidden" name="txtKana" value="<% =apstrKigyo_Nm %>">
					<input type="hidden" name="selFilCD" value="<% =apintFile_CD %>">
					<input type="button" value="企業・店舗(入力条件検索)" style="HEIGHT: 25px;"
					 onclick="frmSelect.submit();" id="button1" name="btnBack">
				</form>
				<%
				end select
				%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>
