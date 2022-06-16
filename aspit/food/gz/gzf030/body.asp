<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->

	<HTML>
	<HEAD>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<LINK rel="StyleSheet" type="text/css" href="<% = PURCHASE_STYLESHEET %>">
	</HEAD>

<%
'変数宣言
	Dim WshNetwork			'ネットワークドライブオブジェクト
	Dim agstrDriveName

	Dim agstrKigyoData()	'検索結果データ(企業・仕入先用)
	Dim aglngKigyoCnt		'検索データ総数(企業・仕入先用)
	Dim agstrTenpoData()	'検索結果データ(店舗・営業所用)
	Dim aglngTenpoCnt		'検索データ総数(店舗・営業所用)
	Dim agstrKTFPathData()	'検索結果データ(配置パス用)
	Dim aglngKTFPathCnt		'検索データ総数(配置パス用)
	Dim agstrKTFileData()	'検索結果データ(配置用)
	Dim aglngKTFileCnt		'検索データ総数(配置用)
	
	Dim agblnResultFlg      '検索結果フラグ
	Dim apintKigyo_From		'検索条件(FROM)
	Dim apintKigyo_To		'検索条件(TO)
	Dim apstrKigyo_Nm		'検索条件(名称)
	Dim apstrSQL			'SQL文格納変数
	
	Dim apstrJouiTitle		'タイトル用変数
	Dim apstrKaiTitle		'タイトル用変数

	Dim apintKigyo_CD		'企業CD
	Dim apintTenpo_CD		'店舗CD
	Dim apintFile_CD		'配置ファイルCD
	Dim apintPhase			'フェイズ
	
	Call asMain()
%>

<%
Sub asMain()

	'検索条件設定
	if Request("txtFrom")<>"" then
		apintKigyo_From = clng(Request("txtFrom"))
	end if

	if Request("txtTo")<>"" then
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
	'Response.Write "selFilCD=" & Request("selFilCD") & "<BR>"

	'変数設定
	apintPhase = Request("hidPhase")	'フェイズ

	'処理分岐
	select Case apintPhase
	Case 0
		'明細表示
		call asEditHTML()
	Case 1
		'対象企業・店舗CDを受取る
		apintKigyo_CD = Request("hidKigyo")	'企業CD
		apintTenpo_CD = Request("hidTenpo")	'店舗CD
		if apintTenpo_CD = "NOSELECT" then
			apintTenpo_CD = "0"
		end if
		'ファイル配置実行
		call asJkkouHTML
	End select
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
	'HTML作成
	apstrJouiTitle = "企業選択"
	apstrKaiTitle = "店舗選択"
		
	'SQL文
	apstrSQL = "SELECT M_企業.企業CD,M_企業.企業略称 "
	apstrSQL = apstrSQL & "FROM M_企業 "
	apstrSQL = apstrSQL & "WHERE M_企業.企業CD IN ("
	apstrSQL = apstrSQL & "    SELECT DISTINCT 企業CD FROM VM_企業店舗別配置ﾌｧｲﾙ情報 "

	if apintFile_CD <> "NOSELECT" then
		apstrSQL = apstrSQL & "    WHERE 配置ﾌｧｲﾙCD = " & apintFile_CD & " "
	end if
	apstrSQL = apstrSQL & ") "

	if apstrKigyo_Nm <> "" then
		apstrSQL = apstrSQL & "and 企業略称 like '%" & apstrKigyo_Nm & "%' "
	end if
	if apintKigyo_From <> "" then
		apstrSQL = apstrSQL & "AND M_企業.企業CD >= " & apintKigyo_From & " "
	end if
	if apintKigyo_To <> "" then
		apstrSQL = apstrSQL & "AND M_企業.企業CD <= " & apintKigyo_To & " "
	end if
	apstrSQL = apstrSQL & "ORDER BY M_企業.企業CD "
	'Response.Write apstrSQL & "<BR>"

	xStr = "SELECT DISTINCT "
	xStr = xStr & "STR(M_店舗.店舗区分,1)+REPLACE(STR(M_店舗.店舗CD,4),' ',0), "
	xStr = xStr & "M_店舗.店舗名称, "
	xStr = xStr & "M_店舗.企業CD, "
	xStr = xStr & "M_店舗.店舗CD "
	xStr = xStr & "FROM M_店舗 "
	xStr = xStr & "  INNER JOIN VM_企業店舗別配置ﾌｧｲﾙ情報 AS aa ON "
	xStr = xStr & "    M_店舗.企業CD = aa.企業CD AND "
	xStr = xStr & "    (M_店舗.店舗CD = aa.店舗CD OR aa.店舗CD = 0) "
	'本部は対象外
	xStr = xStr & "WHERE M_店舗.店舗区分 <> 1 "

	if apintFile_CD <> "NOSELECT" then
		xStr = xStr & "AND 配置ﾌｧｲﾙCD = " & apintFile_CD & " "
		xStr = xStr & "AND M_店舗.店舗CD NOT IN ( "
		xStr = xStr & "       SELECT 店舗CD FROM VM_企業店舗別配置ﾌｧｲﾙ情報 "
		xStr = xStr & "       WHERE 店舗CD <> 0 "
		xStr = xStr & "       AND 配置ﾌｧｲﾙCD <> " & apintFile_CD & " "
		xStr = xStr & "       AND 企業CD= M_店舗.企業CD) "
	end if

	xStr = xStr & "ORDER BY M_店舗.企業CD,M_店舗.店舗CD "
	'Response.Write xStr
%>		
	<SCRIPT Language="JavaScript">
	<!--
	//リスト選択のチェック
	function ChkSelect()
	{	
		if (frmSearch.selComCD.selectedIndex == -1){
			alert('企業を選択してください。');
			return false;
		}
		if (frmSearch.selBrcCD.selectedIndex == -1){
			alert('店舗を選択してください。');
			return false;
		}
		return true;
	}

	//パラメータ文字列の生成－フェイズ1(配置実行)・選択企業・店舗をPOST
	function ParamSet()
	{	
		with (window.document.frmKakunin)
			{
			action = 'kakunin.asp?hidPhase=1'
			action = action + '&hidKigyo=' + document.frmSearch.selComCD.options[document.frmSearch.selComCD.selectedIndex].value
			action = action + '&hidTenpo=' + document.frmSearch.selBrcCD.options[document.frmSearch.selBrcCD.selectedIndex].value
			action = action + '&selFilCD='  + document.frmSearch.selFilCD.value
			action = action + '&txtFrom='  + document.frmSearch.txtFrom.value
			action = action + '&txtTo='    + document.frmSearch.txtTo.value
			action = action + '&txtKana='  + document.frmSearch.txtKana.value;
			}
	}
	//-->
	</script>
<%
	'検索結果データ表示
	call asKekkaTbl(apstrSQL,xStr)
%>
	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asKekkaTbl(apsqlJoui,apsqlKai)
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'*            : Rev 22.6.15　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
	Dim apstrParam

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(apsqlJoui,aglngKigyoCnt,agstrKigyoData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'DBエラー時の処理
		call asDisplayMsg(9)		
		exit sub
	end select   

	call csChgSecondListValue
	
	'検索データの取得       
	agblnResultFlg = cfMkArraySearchData(apsqlKai,aglngTenpoCnt,agstrTenpoData,true)
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'DBエラー時の処理
		call asDisplayMsg(9)		
		exit sub
	end select   

	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト企業毎カウント JAVA格納配列名
	call csMoveArray(agstrKigyoData,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(agblnResultFlg,aglngKigyoCnt,0,2,0,1)	'Java配列セット

	%>

	<BODY onload="csChgSecondListValue(frmSearch.selBrcCD,frmSearch.selComCD.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo,null,true);frmSearch.selBrcCD[0].selected=true;">
	<table WIDTH="70%" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = PURCHASE_TABLE_BORDERCOLOR %> 
	 bordercolordark=<% = PURCHASE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = PURCHASE_TABLE_BORDERCOLORLIGHT %>>
		<form name="frmSearch" method="post" action="SessionSet.asp" target="_parent">
		<TR ALIGN="center">
			<td width="5%" valign=center align=center bgcolor=<% = PURCHASE_TABLE_TITLE %>><FONT color=white><%=apstrJouiTitle%></FONT></td> 
			<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> height=15px width=45%>
			<select name="selComCD" size="10" style="width:100%" 
			onchange="csChgSecondListValue(frmSearch.selBrcCD,frmSearch.selComCD.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo,null,true);">
<%
			call csMakeList(agstrKigyoData,0,1,agstrKigyoData(0,0),false,aglngKigyoCnt)
%>
			</select><input name="hidComName" type="hidden"></td>
			<td width="5%" valign=center align=center bgcolor=<% = PURCHASE_TABLE_TITLE %>>
				<FONT color=white><%=apstrKaiTitle%></FONT>
			</td> 
			<TD NOWRAP bgcolor=<% = PURCHASE_TABLE_FIELD %> height=15px width=45%>
				<select name="selBrcCD" size="10" style="width:100%"></select>
				<input name="hidBrcName" type="hidden">
			</td>
		</tr>
		<input type="hidden" name="selFilCD" value="<% = apintFile_CD %>"></td></tr>
		<input type="hidden" name="txtFrom" value="<% =apintKigyo_From %>">
		<input type="hidden" name="txtTo" value="<% =apintKigyo_To %>">
		<input type="hidden" name="txtKana" value="<% =apstrKigyo_Nm %>">
		</form>
	</TABLE>
	
	<% 'フェイズ1(配置実行) %>
	<center>
	<form method="post" name="frmKakunin" target="fraBody" onsubmit="return false">
		<% 'パラメータ文字列を生成し、SUBMIT %>
		<INPUT type="button" value="ファイル配置実行確認" style="HEIGHT: 25px;"
			onclick="if(ChkSelect()){ParamSet();frmKakunin.submit();}" id=button1 name=btnSerch>
	</form>
	<%
end sub
%>

<%
Sub asJkkouHTML()
'************************************************************************
'*  関数名　　: Sub asJkkouHTML() 
'*  版数　　　: 001
'*  機能概要　: ファイル配置実行処理のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim FSO					'ファイルシステムオブジェクト

	Dim agstrFrFilePath		'ファイル取得元フルパス(店舗毎 or 企業共通：全店対象)
	Dim agstrToFilePath_K	'ファイル配置先パス(企業フォルダ迄)
	Dim agstrToFilePath_T	'ファイル配置先パス(店舗フォルダ迄)
	Dim agstrToFilePath_F	'ファイル配置先フルパス
	Dim apintIndx			'ループ用カウンタ

	on error resume next

	'ネットワークドライブ接続とファイルシステムオブジェクト定義--------------------------
	'ネットワークオブジェクトの初期化
	Set WshNetwork = Nothing

	'ドライブチェック
	if not(asDriveChk()) then 
		WshNetwork.RemoveNetworkDrive agstrDriveName
		Set WshNetwork = Nothing
		exit sub
	end if

	'FileSystemObjectの作成	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	'--------------------------------------------------------------------------------
	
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
	xStr = xStr & "  +convert(varchar,M_店舗.店舗CD)+'\Aspit.cab' AS 配置ﾌﾙﾊﾟｽ, "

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
	'Response.Write xStr & "<BR>"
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

	'ファイル配置処理-----------------------------------------------------------------
	apintIndx = 0
	'最終レコードまでFETCH
	Do until apintIndx > ubound(agstrKTFileData,2)
		'店舗毎のフォルダ存在確認とファイル配置実行------------------------------
		'◆ファイル取得元フルパス
		if trim(agstrKTFileData(5,apintIndx)) = "" or isnull(agstrKTFileData(5,apintIndx)) then
			'ファイル取得元フルパスがNULL及び空白の場合は店舗CD = 0のデータ未存在となる。
			'この場合、配置実行を行わない。
		else
			'ファイル取得元フルパスが格納されている場合はデータ存在となるので配置実行を行う。
			'取得元ファイルの存在チェックはレコード(店舗)毎に異なりうるので毎回行う。

			'◆ファイル配置先パス(配置先&企業CD)
			agstrToFilePath_K = agstrKTFileData(2,apintIndx)	'全レコード共通だが万一削除された場合に対処
			'指定フォルダの存在チェック(配置先&企業CD)
			If NOT FSO.FolderExists(agstrToFilePath_K) Then
				FSO.CreateFolder(agstrToFilePath_K)	'ディレクトリの作成
			End If

			'◆ファイル配置先パス(配置先&企業CD&店舗CD)
			agstrToFilePath_T = agstrKTFileData(3,apintIndx)	'レコード毎に値が異なる
			'指定フォルダの存在チェック(配置先&企業CD&店舗CD)
			If NOT FSO.FolderExists(agstrToFilePath_T) Then
				FSO.CreateFolder(agstrToFilePath_T)	'ディレクトリの作成
			End If

			'◆ファイル取得元フルパス(取得元&企業CD&店舗CD&ファイル名)
			agstrFrFilePath = agstrKTFileData(5,apintIndx)
			'指定ファイルの存在チェック(店舗毎)
			If NOT FSO.FileExists(agstrFrFilePath) Then
				call asDisplayMsg(12)
				exit sub
			End If

			'ファイルコピー
			'◆ファイル配置先フルパス(配置先&企業CD&店舗CD&ファイル名)
			agstrToFilePath_F = agstrKTFileData(4,apintIndx)	'レコード毎に値が異なる

			'指定フォルダへファイルをCOPY
			'コピー元：agstrFrFilePath
			'コピー先：agstrToFilePath_F
			FSO.CopyFile agstrFrFilePath,agstrToFilePath_F
		end if
		'---------------------------------------------------------------------
		'カウンタのインクリメント
		apintIndx = apintIndx + 1
	loop
	'--------------------------------------------------------------------------------
	
	if err.number <>0 then
		'異常終了
		call asDisplayMsg(29)
	end if

	'正常終了
	call asDisplayMsg(20)

End sub
%>

<%
function asDriveChk()
'************************************************************************
'*  関数名　　: asDriveChk() 
'*  版数　　　: 001
'*  機能概要　: ドライブ・フォルダチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2003/03/31 Ver 001 版数を001とする  by toho大森
'************************************************************************
	Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
	Dim xTime			'時間カウント変数
	Dim xCnt			'トライ回数カウント変数
	Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
	Dim xTryCnt			'ネットワークドライブ接続トライ回数

	on error resume next
	
	asDriveChk = false

	'ネットワークドライブの作成
	Set WshNetwork = CreateObject("WScript.Network")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					call asDisplayMsg(15)
					exit function
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false

	IF ERR.NUMBER <> 0 THEN
		call asDisplayMsg(11)
		exit function
	END IF

	asDriveChk = true

end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
	Dim FS               'FileSystemObject
	Dim i
	Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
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
	case 11
		apstrMsg = "ファイル操作エラー<br>システム管理者にご連絡下さい。"
	case 12
		apstrMsg = "配置するファイルがサーバに存在しません。<br>システム管理者にご連絡下さい。"
	case 13
		apstrMsg = "選択した企業・店舗のファイル配置データはありませんでした。"
	case 14
		apstrMsg = "選択した企業・店舗のファイル配置データがユーザにより削除されています。<br>配置実行をやり直してください。"
	case 15
		apstrMsg = "只今サーバーが込み合っています。しばらくしてからもう一度行ってください。"
	case 20
		apstrMsg = "ファイルの配置が終了しました。"
	case 29
		apstrMsg = "ファイルの配置中にエラーが発生しました。<br>システム管理者にご連絡下さい。"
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
					'共有ドライブを削除
					WshNetwork.RemoveNetworkDrive agstrDriveName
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
