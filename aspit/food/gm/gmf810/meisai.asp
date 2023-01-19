<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../common/getChannel.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー部門マスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*                : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************

Const NAME_MAXLENGTH = "30"		

	Dim agintIndx 			'カウンタ
	Dim agstrTenpoData()	'検索結果データ
	Dim agintTenpoCnt		'検索データ総数
	Dim agstrGroupData()	'検索結果データ
	Dim agintGroupCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
    Dim agstrHanbaichData()	        '検索結果データ(販売チャネル)
	Dim agintHanbaichTotalData		'検索データ総数(販売チャネル)

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintTenpoCd		'店舗CD
	Dim agintBumonCd		'ﾒﾆｭｰ部門CD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrBumonNm		'ﾒﾆｭｰ部門名称
	Dim agintGroupCd		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agintGroupNm		'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	dim apintRecCont
	Dim agintHanbaichCd	  '販売チャネルCD
    Dim agintHanbaichNm   '販売チャネル名称

	'メイン
	call asMain
	
sub asMain()
'************************************************************************
'*  関数名　　: asMain
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintTenpoCd = Request("selTenpoCd")	'店舗CD
	agintBumonCd = Request("txtBumonCd")	'ﾒﾆｭｰ部門CD
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	agstrBumonNm = Request("hidBumonNm")	'ﾒﾆｭｰ部門名称
	agintGroupCd = Request("selGroupCd")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agintGroupNm = Request("hidGroupNm")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	agintHanbaichCd = Request("hidHanbaichCd")	    '販売チャネルCD
    agintHanbaichNm = Request("agintHanbaichNm")	'販売チャネル名称

	'フェイズ設定
	apintPhase = Request("hidPhase")

	select Case apintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2,3,4
	'新規登録
		call asShinkiHTML
	Case 7
	'データ削除終了
		call asDelHTML
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  版数　　　: 001
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 大谷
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

	//更新データチェック
	function ChkKakunin()
	{
		//ﾒﾆｭｰ部門名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidBumonNm","ﾒﾆｭｰ部門名称" %>
		//ﾒﾆｭｰ部門名称文字数チェック
		<% csChkLength "document.frmKakunin.hidBumonNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰ部門CDブランクチェック
		<% csIsBlank "document.frmKakunin.txtBumonCd","ﾒﾆｭｰ部門ｺｰﾄﾞ" %>
		//ﾒﾆｭｰ部門CDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtBumonCd" %>
		//ﾒﾆｭｰ部門CD数値チェック
		<% csIsCode "document.frmKakunin.txtBumonCd" %>
		if (ChkKakunin()==false){return false}
		//ﾒﾆｭｰ部門CDブランクチェック
		<% csIsBlank "document.frmKakunin.selGroupCd","ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" %>
		return true;
	}
	//-->
	</script>
<%
end Sub
%>

<%
Sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai
'*  版数　　　: 001
'*  機能概要　: ﾌｨｰﾙﾄﾞデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
dim xTemp

'on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(1)
			exit sub
		end if
	end if
		

	objRS.close

	'SQL文作成
	xStr ="SELECT M_店舗.店舗CD, M_店舗.店舗名称, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(M_店舗ﾒﾆｭｰ部門.販売チャネルCD ,0) AS 販売チャネルCD"
	xStr = xStr & " FROM VM_店舗ﾒﾆｭｰ部門_項目追加 AS M_店舗ﾒﾆｭｰ部門,M_店舗"
	xStr = xStr & " WHERE M_店舗ﾒﾆｭｰ部門.店舗CD = M_店舗.店舗CD AND M_店舗ﾒﾆｭｰ部門.企業CD = M_店舗.企業CD " 
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd & ""
	xStr = xStr & " AND M_店舗ﾒﾆｭｰ部門.店舗CD = " & agintTenpoCd & " AND M_店舗ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD = " & agintBumonCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrTenpoNm = objRS("店舗名称")
			agintTenpoCd = objRS("店舗CD") 
			agintBumonCd = objRS("ﾒﾆｭｰ部門CD")
			agstrBumonNm = objRS("ﾒﾆｭｰ部門名称")
			agintGroupCd = objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD")
	        agintHanbaichCd = objRS("販売チャネルCD")
			'データベース接続解除
			call cfCloseDatabase

			call asMeisaiHTML
			exit sub
		end if
	end if
	

	'データベース接続解除
	call cfCloseDatabase
end sub
%>
	
<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: asMeisaiHTML
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

	xStr = "SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD "
	xStr = xStr & "FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ INNER JOIN M_店舗 "
	xStr = xStr & "ON	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " "
	xStr = xStr & "AND	 M_店舗.店舗CD = " & agintTenpoCd & " "
	xStr = xStr & "ORDER BY M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"


	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintGroupCnt,agstrGroupData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.hidBumonNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintTenpoCd %></label>
						<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>"></td></tr>
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintBumonCd %></label>
						<input type="hidden" name="txtBumonCd" value="<% = agintBumonCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					 <input name="hidBumonNm" value="<% = agstrBumonNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="30">
					 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="GroupList" name="selGroupCd" style="WIDTH:215px">
<%
					call csMakeList(agstrGroupData,0,1,agintGroupCd,false,agintGroupCnt)
%>
						</select>
						<input type="hidden" name="hidGroupNm"></td></tr>
                <tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HanbaichList" name="selHanbaichCd" style="WIDTH:215px">
<%
					call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>
						</select>
                        <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                        <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>">
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
				<tr>
					<td align="center">
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
                                                                                                                        frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                                        frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                                        frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;
                                                                                                                        if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;
                                                                                                      frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                      frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                      frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;
                                                                                                      frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;
                                                                                                          frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                          frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                          frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: asShinkiHTML 
'*  版数　　　: 001
'*  機能概要　: 新規登録/複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
'HTML作成

	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称 FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " and 店舗区分=0"
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTenpoCnt,agstrTenpoData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ
	xStr = "SELECT 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WHERE 企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	
	xStr = "select 店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 from M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xStr = xStr & "inner join M_店舗 on "
	xStr = xStr & "M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD AND "
	xStr = xStr & "M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	xStr = xStr & "WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & aglngKigyoCd
	xStr = xStr & " ORDER BY 店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"
	
	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintGroupCnt,agstrGroupData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(7)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	cgstrSecondValueNm	= "valMenuGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuGroup"								'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoData,cgintFirst)						'配列セット(店舗)
	call csMoveArray(agstrGroupData,cgintSecond)					'配列セット(ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	call csMakeSecondArray(agblnResultFlg,agintTenpoCnt,0,0,1,2)	'Java配列セット
	call csChgSecondListValue

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selTenpoCd.focus();csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintGroupCd%>',false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selTenpoCd" style="WIDTH:215px" 
						onchange="csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selTenpoCd.selectedIndex,null,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);">
<%
					call csMakeList(agstrTenpoData,0,1,agintTenpoCd,false,agintTenpoCnt)
%>
						</select>
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNM %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門ｺｰﾄﾞ</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtBumonCd" style="text-align:right" value="<%=agintBumonCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰ部門名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonNm" style="HEIGHT: 22px; WIDTH:215px" value="<%=agstrBumonNm%>" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="GroupList" name="selGroupCd" style="WIDTH:215px">
						</select>
						<input type="hidden" name="hidGroupNm"></td></tr>
				<tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HanbaichList" name="selHanbaichCd" style="WIDTH:215px">
<%
					call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>
						</select>
                        <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                        <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>"></td></tr>
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
                                                                                                      frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                      frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                      frmKakunin.hidTenpoNm.value=frmKakunin.selTenpoCd[frmKakunin.selTenpoCd.selectedIndex].text;frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selTenpoCd.selectedIndex,'<%=agintGroupCd%>',false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);"></td></tr>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>

<%
Sub asKoushinHTML()
'************************************************************************
'*  関数名　　: asKoushinHTML
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
	dim xTemp

'on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(8)
		exit sub
	end if
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(9)
		exit sub
	end if
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ INNER JOIN M_店舗 "
	xStr = xStr & "ON	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_店舗.企業CD "
	xStr = xStr & "AND	M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_店舗.業態CD "
	xStr = xStr & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & agintTenpoCd & " "
	xStr = xStr & "AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		call asDisplayMsg(7)
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

    on error resume next
	
    'SQL文作成
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_店舗ﾒﾆｭｰ部門"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd
	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(9)
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			objConn.BeginTrans	'トランザクション開始

			'データ更新(M_店舗ﾒﾆｭｰ部門)
			xStr = " UPDATE M_店舗ﾒﾆｭｰ部門 SET" & _
				 " ﾒﾆｭｰ部門名称 = '" & agstrBumonNm & "'" & _
				 ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd & _
				 ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				 ",更新日付 = '" & cfSetDatetime() & "'" & _
				 " WHERE 企業CD = " & aglngKigyoCd & _
				 " AND 店舗CD = " & agintTenpoCd & _
				 " AND ﾒﾆｭｰ部門CD = " & agintBumonCd	
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
                exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

    		'データ更新(M_店舗ﾒﾆｭｰ部門_販売チャネル)
			xStr = " MERGE INTO M_店舗ﾒﾆｭｰ部門_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & agintTenpoCd & " AS 店舗CD " & _
                   "        ," & agintBumonCd & " AS ﾒﾆｭｰ部門CD " & _
                   "        ," & agintHanbaichCd & " AS 販売チャネルCD " & _
                   "        ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "& _
                   "        ,'" & cfSetDatetime() & "' AS 更新日付 " & _
                   "    ) AS B " & _
                   "    ON " & _
                   "    ( " & _
                   "       A.企業CD = B.企業CD " & _
                   "       AND A.店舗CD = B.店舗CD " & _
                   "       AND A.ﾒﾆｭｰ部門CD = B.ﾒﾆｭｰ部門CD " & _
                   "    ) " & _
                   "    WHEN MATCHED THEN " & _
                   "        UPDATE SET " & _
                   "             販売チャネルCD = B.販売チャネルCD " & _
                   "            ,ﾕｰｻﾞID = B.ﾕｰｻﾞID " & _
                   "            ,更新日付 = B.更新日付 " & _
                   "    WHEN NOT MATCHED THEN " & _
                   "        INSERT ( " & _
                   "            企業CD " & _
                   "            , 店舗CD " & _
                   "            , ﾒﾆｭｰ部門CD " & _
                   "            , 販売チャネルCD " & _
                   "            , ﾕｰｻﾞID " & _
                   "            , 更新日付 " & _
                   "        ) " & _
                   "        VALUES " & _
                   "        ( " & _
                   "             B.企業CD " & _
                   "            ,B.店舗CD " & _
                   "            ,B.ﾒﾆｭｰ部門CD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
                exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(6)
    			objConn.CommitTrans 'コミット
			end if
		end if
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>



<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'************************************************************************
	dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	objConn.BeginTrans	'トランザクション開始
    
    'SQL文作成(M_店舗ﾒﾆｭｰ部門)
	xStr ="DELETE FROM M_店舗ﾒﾆｭｰ部門 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
        objConn.RollbackTrans 'ロールバック
        exit sub
	end if
	
	'SQL文作成(M_店舗ﾒﾆｭｰ部門_販売チャネル)
	xStr ="DELETE FROM M_店舗ﾒﾆｭｰ部門_販売チャネル WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
        objConn.RollbackTrans 'ロールバック
        exit sub
	else	
		call asDisplayMsg(5)
        objConn.CommitTrans 'コミット
	end if

	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: asTourokuHTML 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
	dim xTemp

on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_店舗存在チェック
	xStr ="SELECT 店舗CD FROM M_店舗 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_店舗ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(9)
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	objRS.Close
	
	xStr ="SELECT 企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(販売チャネルCD ,0) AS 販売チャネルCD,ﾕｰｻﾞID,更新日付 FROM VM_店舗ﾒﾆｭｰ部門_項目追加"

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(9)
	else	
	    objConn.BeginTrans	'トランザクション開始
		
        'SQL文作成(M_店舗ﾒﾆｭｰ部)
		xStr=" INSERT INTO M_店舗ﾒﾆｭｰ部門 (企業CD,店舗CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称," & _
			 " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
			 "," & agintTenpoCd & "," & agintBumonCd & ",'" & agstrBumonNm & "'" & _
			 ",'" & agintGroupCd & "'," & "'" & Session("LogonID") & "'" & _
			 ",'" & cfSetDatetime() & "'" & ")"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
            objConn.RollbackTrans 'ロールバック
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if

        'SQL文作成(M_店舗ﾒﾆｭｰ部門_販売チャネル)
		xStr = " MERGE INTO M_店舗ﾒﾆｭｰ部門_販売チャネル AS A " & _
               "    USING " & _
               "    (SELECT " & _
               "         " & aglngKigyoCd & " AS 企業CD " & _
               "        ," & agintTenpoCd & " AS 店舗CD " & _
               "        ," & agintBumonCd & " AS ﾒﾆｭｰ部門CD " & _
               "        ," & agintHanbaichCd & " AS 販売チャネルCD " & _
               "        ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "& _
               "        ,'" & cfSetDatetime() & "' AS 更新日付 " & _
               "    ) AS B " & _
               "    ON " & _
               "    ( " & _
               "       A.企業CD = B.企業CD " & _
               "       AND A.店舗CD = B.店舗CD " & _
               "       AND A.ﾒﾆｭｰ部門CD = B.ﾒﾆｭｰ部門CD " & _
               "    ) " & _
               "    WHEN MATCHED THEN " & _
               "        UPDATE SET " & _
               "             販売チャネルCD = B.販売チャネルCD " & _
               "            ,ﾕｰｻﾞID = B.ﾕｰｻﾞID " & _
               "            ,更新日付 = B.更新日付 " & _
               "    WHEN NOT MATCHED THEN " & _
               "        INSERT ( " & _
               "            企業CD " & _
               "            , 店舗CD " & _
               "            , ﾒﾆｭｰ部門CD " & _
               "            , 販売チャネルCD " & _
               "            , ﾕｰｻﾞID " & _
               "            , 更新日付 " & _
               "        ) " & _
               "        VALUES " & _
               "        ( " & _
               "             B.企業CD " & _
               "            ,B.店舗CD " & _
               "            ,B.ﾒﾆｭｰ部門CD " & _
               "            ,B.販売チャネルCD " & _
               "            ,B.ﾕｰｻﾞID " & _
               "            ,B.更新日付 " & _
               "        ); "
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
            objConn.RollbackTrans 'ロールバック
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
            objConn.CommitTrans 'コミット
		end if
	end if

	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2001/12/20 Ver 001 版数を001とする  by 大谷
'*            : Rev 22.7.19 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗コード「" & agintTenpoCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "メニュー部門コード「" & agintBumonCd & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "メニュー部門コード「" & agintBumonCd & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 7
		apstrMsg = "メニューグループマスタが登録されていません"
	case 8
		apstrMsg = "企業マスタが登録されていません"
	case 9
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
	
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
				<center>
				<font color="red"><strong><%=apstrMsg%></strong></font>
<%
	if apintMsgCd=3 then
%>
				<form action="meisai.asp" method="post" target="fraMeisai" id="form1" name="form1">
					<input type="hidden" name="hidPhase" value="3">
					<input type="hidden" name="txtBumonCd" value="<% = agintBumonCd %>">
					<input type="hidden" name="selTenpoCd" value="<% = agintTenpoCd %>">
					<input type="hidden" name="hidBumonNm" value="<% = agstrBumonNm %>">
                    <input type="hidden" name="hidHanbaichCd" value="<% = agintHanbaichCd %>">
					<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form>
<%
	end if
%>
				</center></td></tr>
		</table>
	</body>
	
	</html>
	<% 

End sub
%>

