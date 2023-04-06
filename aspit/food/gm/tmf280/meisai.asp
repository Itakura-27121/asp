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
'*  機能概要　　　: メニューグループマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*                : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
Const NAME_MAXLENGTH = "30"		


	Dim agintIndx 			'カウンタ
	Dim agstrGyotaiData()	'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim agstrHanbaichData()	        '検索結果データ(販売チャネル)
	Dim agintHanbaichTotalData		'検索データ総数(販売チャネル)
	Dim aglngKigyoCd		'企業コード
	dim apintRecCont
	
	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintGyotaiCd		'業態CD
	Dim agintGroupCd		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agstrGyotaiNm		'業態名称
	Dim agstrGroupNm		'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	Dim agintHanbaichCd	    '販売チャネルCD
    Dim agintHanbaichNm     '販売チャネル名称
	
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintGyotaiCd = Request("selGyotaiCd")	'業態CD
	agintGroupCd = Request("txtGroupCd")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agstrGyotaiNm = Request("hidGyotaiNm")	'業態名称
	agstrGroupNm = Request("hidGroupNm")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	agintHanbaichCd = Request("hidHanbaichCd")	'販売チャネルCD(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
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
'*  更新履歴　: 2001/02/28 Ver 001 版数を001とする  by 山村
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
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称ブランクチェック
		<% csIsBlank "document.frmKakunin.hidGroupNm","ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" %>
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称文字数チェック
		<% csChkLength "document.frmKakunin.hidGroupNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCDブランクチェック
		<% csIsBlank "document.frmKakunin.txtGroupCd","ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ" %>
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtGroupCd" %>
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCD数値チェック
		<% csIsCode "document.frmKakunin.txtGroupCd" %>
		if (ChkKakunin()==false){return false}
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
'*  更新履歴　: 2001/03/14 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************

on error resume next
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd
	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
		exit sub
	else
		if objRS.EOF then
			call asDisplayMsg(1)
			exit sub
		end if
	end if
		
	objRS.close

	'SQL文作成
	xStr ="SELECT M_業態.業態CD, M_業態.業態名称, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD, M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称, ISNULL(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.販売チャネルCD ,0) AS 販売チャネルCD"
	xStr = xStr & " FROM VM_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_項目追加 AS M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ,M_業態 "
	xStr = xStr & " WHERE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = M_業態.業態CD AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = M_業態.企業CD " 
	xStr = xStr & " AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.企業CD = " & aglngKigyoCd & " AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.業態CD = " & agintGyotaiCd & " AND M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

	objRS.Open xStr,objConn

	if err<>0 then
		call asDisplayMsg(99)
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrGyotaiNm = objRS("業態名称")
			agintGyotaiCd = objRS("業態CD") 
			agintGroupCd = objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD")
			agstrGroupNm = objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称")
	        agintHanbaichCd = objRS("販売チャネルCD")
	
			call asMeisaiHTML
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2001/02/28 Ver 002 複写登録ﾎﾞﾀﾝ追加 by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.hidGroupNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintGyotaiCd %></label>
						<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrGyotaiNm %></label>
						<input type="hidden" name="hidGyotaiNm" value="<% = agstrGyotaiNm %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintGroupCd %></label>
						<input type="hidden" name="txtGroupCd" value="<% = agintGroupCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					   <input name="hidGroupNm" value="<% = agstrGroupNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="30">
					   <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
                <tr HEIGHT="26px">
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="Select1" name="selHanbaichCd" style="WIDTH:215px">
<%
					call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>
						</select>
                        <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                        <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>">
						</td></tr>        
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
				<tr>
					<td align="center">
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
                                                                                                                        frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                                        frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                                        if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7;
                                                                                                      frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                      frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                      frmKakunin.submit();" id="button2" name="btnDelete" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';
                                                                                                          frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                          frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                          frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
'HTML作成

	'M_業態検索
	'SQL文
	xStr = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 業態CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintTotalData,agstrGyotaiData,True)
		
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

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selGyotaiCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr HEIGHT="26px">
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業態名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selGyotaiCd" style="WIDTH:215px">
<%
					call csMakeList(agstrGyotaiData,0,1,agintGyotaiCd,false,agintTotalData)
%>
						</select>
						<input type="hidden" name="hidGyotaiNm" value="<%= agstrGyotaiNM %>"></td></tr>
				<tr HEIGHT="26px">
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtGroupCd" style="text-align:right" value="<%=agintGroupCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr HEIGHT="26px">
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidGroupNm" style="HEIGHT: 22px; WIDTH:215px" value="<%=agstrGroupNm%>" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
                <tr HEIGHT="26px">
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="Select2" name="selHanbaichCd" style="WIDTH:215px">
<%
					call csMakeList(agstrHanbaichData,0,1,agintHanbaichCd,true,agintHanbaichTotalData)
%>
						</select>
                        <input type="hidden" name="hidHanbaichNm" value="<%= agintHanbaichNm %>">
                        <input type="hidden" name="hidHanbaichCd" value="<%= agintHanbaichCd %>">
						</td></tr>        
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;
                                                                                                      frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
                                                                                                      frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
                                                                                                      frmKakunin.hidGyotaiNm.value=frmKakunin.selGyotaiCd[frmKakunin.selGyotaiCd.selectedIndex].text;
                                                                                                      if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
					    <input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td></tr>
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
	dim xTemp
on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = "  & agintGyotaiCd
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ISNULL(販売チャネルCD ,0) AS 販売チャネルCD,ﾕｰｻﾞID,更新日付 FROM VM_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_項目追加"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
	    call asDisplayMsg(9)
	else
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			'データ更新
			'objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称") = agstrGroupNm
            'objRS("販売チャネルCD") = agintHanbaichCd
			'objRS("ﾕｰｻﾞID") = Session("LogonID")
			'objRS("更新日付") = cfSetDatetime()
			'objRS.Update
			
    	    objConn.BeginTrans

    		'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
			xStr = " UPDATE M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ SET" & _
				   " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = '" & agstrGroupNm & "'" & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 業態CD = " & agintGyotaiCd & _
				   " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
	    	if err<>0 then
        		objConn.RollbackTrans
		        'ﾒｯｾｰｼﾞ表示
    			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	    		call asDisplayMsg(99)
		    	'データベース接続解除
			    call cfCloseDatabase
			    exit sub
    	    end if

    		'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル)
			xStr = " MERGE INTO M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & agintGyotaiCd & " AS 業態CD " & _
                   "        ," & agintGroupCd & " AS ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " & _
                   "        ," & agintHanbaichCd & " AS 販売チャネルCD " & _
                   "        ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "& _
                   "        ,'" & cfSetDatetime() & "' AS 更新日付 " & _
                   "    ) AS B " & _
                   "    ON " & _
                   "    ( " & _
                   "       A.企業CD = B.企業CD " & _
                   "       AND A.業態CD = B.業態CD " & _
                   "       AND A.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = B.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " & _
                   "    ) " & _
                   "    WHEN MATCHED THEN " & _
                   "        UPDATE SET " & _
                   "             販売チャネルCD = B.販売チャネルCD " & _
                   "            ,ﾕｰｻﾞID = B.ﾕｰｻﾞID " & _
                   "            ,更新日付 = B.更新日付 " & _
                   "    WHEN NOT MATCHED THEN " & _
                   "        INSERT ( " & _
                   "            企業CD " & _
                   "            , 業態CD " & _
                   "            , ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " & _
                   "            , 販売チャネルCD " & _
                   "            , ﾕｰｻﾞID " & _
                   "            , 更新日付 " & _
                   "        ) " & _
                   "        VALUES " & _
                   "        ( " & _
                   "             B.企業CD " & _
                   "            ,B.業態CD " & _
                   "            ,B.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "

			objConn.EXECUTE xStr,apintRecCont
		
		    if err<>0 then
   		        objConn.RollbackTrans
    		    'ﾒｯｾｰｼﾞ表示
	    		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    	call asDisplayMsg(99)
			    'データベース接続解除
	    		call cfCloseDatabase
		    	exit sub
		    else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(6)
			end if

    	    objConn.CommitTrans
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
	dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if

	objConn.BeginTrans

	'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	xStr ="DELETE FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
   	    objConn.RollbackTrans
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if

	'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル)
	xStr ="DELETE FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

	'データ削除
	objConn.execute xStr

	if err<>0 then
   	    objConn.RollbackTrans
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		call asDisplayMsg(5)
	end if
	
	objConn.CommitTrans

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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
	dim xTemp
on error resume next

	'M_企業存在チェック
	xStr ="SELECT 企業CD FROM M_企業 WHERE 企業CD = " & aglngKigyoCd 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	'M_業態存在チェック
	xStr ="SELECT 業態CD FROM M_業態 "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = "  & agintGyotaiCd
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
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd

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
	
	xStr ="SELECT 企業CD,業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(販売チャネルCD ,0) AS 販売チャネルCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾕｰｻﾞID,更新日付 FROM VM_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_項目追加"

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call asDisplayMsg(9)
	else	
		'データ登録
		'objRS.AddNew 
		'objRS("企業CD") = aglngKigyoCd
		'objRS("業態CD") = agintGyotaiCd
		'objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD") = agintGroupCd
        'objRS("販売チャネルCD") = agintHanbaichCd
		'objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称") = agstrGroupNm
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS("更新日付") = cfSetDatetime() 
		'objRS.Update
		'call asDisplayMsg(4)
	
	    objConn.BeginTrans

		'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
		xStr=" INSERT INTO M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ (企業CD,業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD," & _
			 " ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
			 "," & agintGyotaiCd & "," & agintGroupCd & _
			 ",'" & agstrGroupNm & "','" & Session("LogonID") & "'" & _
			 ",'" & cfSetDatetime() & "'" & ")"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		if err<>0 then
    		objConn.RollbackTrans
		    'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
    	end if

		'SQL文(M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル)
		xStr=" INSERT INTO M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ_販売チャネル (企業CD,業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,販売チャネルCD," & _
			 " ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
			 "," & agintGyotaiCd & "," & agintGroupCd & "," & agintHanbaichCd & _
			 ",'" & Session("LogonID") & "'" & _
			 ",'" & cfSetDatetime() & "'" & ")"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont

		if err<>0 then
    		objConn.RollbackTrans
		    'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		end if

	    objConn.CommitTrans	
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3  V2A9-293 販売チャネル別利益管理機能の作成について  by 白水   
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態コード「" & agintGyotaiCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "メニューグループコード「" & agintGroupCd & "」は、他のユーザによりデータが削除されています"
	case 3
		apstrMsg = "メニューグループコード「" & agintGroupCd & "」は登録済みです"
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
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
					<input type="hidden" name="txtGroupCd" value="<% = agintGroupCd %>">
					<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>">
					<input type="hidden" name="hidGroupNm" value="<% = agstrGroupNm %>">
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

