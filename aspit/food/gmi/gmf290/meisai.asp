<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************	
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../gm/common/getChannel.asp"-->
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メニュー部門マスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/01/10 Ver 001 版数を001とする  by 山村
'				  : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*                : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************

Const NAME_MAXLENGTH = "30"		

	Dim agintIndx 			'カウンタ
	Dim agstrGyotaiData()	'検索結果データ
	Dim agintGyotaiCnt		'検索データ総数
	Dim agstrGroupData()	'検索結果データ
	Dim agintGroupCnt		'検索データ総数
	Dim agstrBumonxData()	'検索結果データ	
	Dim agintBumonxCnt		'検索データ総数
	Dim agblnResultFlg		'検索結果
	Dim aglngKigyoCd		'企業コード
	Dim agstrHanbaichData()	        '検索結果データ(販売チャネル)
	Dim agintHanbaichTotalData		'検索データ総数(販売チャネル)

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintGyotaiCd		'業態CD
	Dim agintBumonCd		'ﾒﾆｭｰ部門CD
	Dim agstrGyotaiNm		'業態名称
	Dim agstrBumonNm		'ﾒﾆｭｰ部門名称
	Dim agintGroupCd		'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agintGroupNm		'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	Dim agintBumonxCd		'部門CD		
	Dim agstrBumonxNm		'部門名称
	dim apintRecCont
	Dim agintHanbaichCd	  '販売チャネルCD
    Dim agintHanbaichNm   '販売チャネル名称
	
	Dim agblnBumonxDp		'部門ｾﾚｸﾄﾎﾞｯｸｽ表示判別
	'メイン
	call asMain
	
sub asMain()
	
	Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintGyotaiCd = Request("selGyotaiCd")	'業態CD
	agintBumonCd = Request("txtBumonCd")	'ﾒﾆｭｰ部門CD
	agstrGyotaiNm = Request("hidGyotaiNm")	'業態名称
	agstrBumonNm = Request("hidBumonNm")	'ﾒﾆｭｰ部門名称
	agintGroupCd = Request("selGroupCd")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agintGroupNm = Request("hidGroupNm")	'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	agintBumonxCd = Request("selBumonxCd")	'部門CD
	agstrBumonxNm = Request("hidBumonxNm")	'部門名称
	agintHanbaichCd = Request("hidHanbaichCd")	    '販売チャネルCD
    agintHanbaichNm = Request("agintHanbaichNm")	'販売チャネル名称
	
	'フェイズ設定
	apintPhase = Request("hidPhase")

	agblnBumonxDp = afDispBumonx(Request("hidPhase"))
	if agblnBumonxDp = SQL_NG then
		exit sub
	end if
	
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
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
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
		<% csIsBlankSecond "document.frmKakunin.hidBumonNm","ﾒﾆｭｰ部門名称" %>
		//ﾒﾆｭｰ部門名称文字数チェック
		<% csChkLength "document.frmKakunin.hidBumonNm",NAME_MAXLENGTH %>
		return true;
	}
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰ部門CDブランクチェック
		<% csIsBlankSecond "document.frmKakunin.txtBumonCd","ﾒﾆｭｰ部門ｺｰﾄﾞ" %>
		//ﾒﾆｭｰ部門CDを全角から半角へ変換
		<% csToHankaku "document.frmKakunin.txtBumonCd" %>
		//ﾒﾆｭｰ部門CD数値チェック
		<% csIsCode "document.frmKakunin.txtBumonCd" %>
		if (ChkKakunin()==false){return false}
		//ﾒﾆｭｰ部門CDブランクチェック
		<% csIsBlankSecond "document.frmKakunin.selGroupCd","ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称" %>
		return true;
	}
	


	//登録ボタン押下時
	function ClickTouroku()
	{
	frmKakunin.hidPhase.value=8;
	frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
	frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
	frmKakunin.hidGyotaiNm.value=frmKakunin.selGyotaiCd[frmKakunin.selGyotaiCd.selectedIndex].text;
	frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;
	//部門ｾﾚｸﾄﾎﾞｯｸｽ表示時処理
	<% if agblnBumonxDp = True then %>
		frmKakunin.hidBumonxNm.value=frmKakunin.selBumonxCd[frmKakunin.selBumonxCd.selectedIndex].text;
	<% end if %>
	if (ChkShinki()){frmKakunin.submit();}
	}
	//更新ボタン押下時
	function ClickKoushin()
	{
	frmKakunin.hidPhase.value=9;
	frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
	frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
	frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;
	//部門ｾﾚｸﾄﾎﾞｯｸｽ表示時処理
	<% if agblnBumonxDp = True then %>
		frmKakunin.hidBumonxNm.value=frmKakunin.selBumonxCd[frmKakunin.selBumonxCd.selectedIndex].text;
	<% end if %>
	if (ChkKakunin()){frmKakunin.submit();}
	}
	//削除ボタン押下時
	function ClickDelete()
	{
	frmKakunin.hidPhase.value=7;
	frmKakunin.hidHanbaichCd.value=frmKakunin.selHanbaichCd.value;
	frmKakunin.hidHanbaichNm.value=frmKakunin.selHanbaichCd[frmKakunin.selHanbaichCd.selectedIndex].text;
	frmKakunin.hidGroupNm.value=frmKakunin.selGroupCd[frmKakunin.selGroupCd.selectedIndex].text;
	<% if agblnBumonxDp = True then %>
		frmKakunin.hidBumonxNm.value=frmKakunin.selBumonxCd[frmKakunin.selBumonxCd.selectedIndex].text;
	<% end if %>
	frmKakunin.submit();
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
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
dim xTemp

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
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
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
	xStr ="SELECT M_業態.業態CD, M_業態.業態名称, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD, M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門名称,M_ﾒﾆｭｰ部門.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(M_ﾒﾆｭｰ部門.販売チャネルCD ,0) AS 販売チャネルCD"
	xStr = xStr & " FROM VM_ﾒﾆｭｰ部門_項目追加 AS M_ﾒﾆｭｰ部門,M_業態"
	xStr = xStr & " WHERE M_ﾒﾆｭｰ部門.業態CD = M_業態.業態CD AND M_ﾒﾆｭｰ部門.企業CD = M_業態.企業CD " 
	xStr = xStr & " AND M_ﾒﾆｭｰ部門.企業CD = " & aglngKigyoCd & " AND M_ﾒﾆｭｰ部門.業態CD = " & agintGyotaiCd  & " AND M_ﾒﾆｭｰ部門.ﾒﾆｭｰ部門CD = " & agintBumonCd

	objRS.Open xStr,objConn

	if err<>0 then
		call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
	else
		if objRS.EOF then
			call asDisplayMsg(2)
		else
			agstrGyotaiNm = objRS("業態名称")
			agintGyotaiCd = objRS("業態CD") 
			agintBumonCd = objRS("ﾒﾆｭｰ部門CD")
			agstrBumonNm = objRS("ﾒﾆｭｰ部門名称")
			agintGroupCd = objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD")
			agintHanbaichCd = objRS("販売チャネルCD")

			objRS.close
			'データベース接続解除
			call cfCloseDatabase
			
			if agblnBumonxDp = True then
				
				'データベース接続
				if cfConnectDatabase=false then
					call asDisplayMsg(99)
					exit sub
				end if
				
				xStr = "SELECT M_部門別売上設定.部門CD,M_部門.部門名称 FROM M_部門別売上設定,M_部門"
				xStr = xStr & " WHERE M_部門.部門CD = M_部門別売上設定.部門CD AND M_部門.企業CD = M_部門別売上設定.企業CD"
				xStr = xStr & " AND M_部門別売上設定.企業CD = " & aglngKigyoCd & " AND M_部門別売上設定.業態CD = " & agintGyotaiCd  & " AND M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
				
				objRS.Open xStr,objConn
				if objRS.EOF = false then
					agintBumonxCD = objRS("部門CD")
					agstrBumonxNm = objRS("部門名称")
				end if
			end if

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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2001/02/28 Ver 002 複写登録ﾎﾞﾀﾝ追加 by 山村
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apstrEnable
	
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

	'ｾﾚｸﾄﾎﾞｯｸｽのデータ取得SQL(ﾒﾆｭｰｸﾞﾙｰﾌﾟ）
	xStr = "SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,業態CD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  
	xStr = xStr & " ORDER BY ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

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
	
	if agblnBumonxDp = True then 
		'ｾﾚｸﾄﾎﾞｯｸｽのデータ取得SQL(部門）
		xStr = ""
		xStr = xStr & " SELECT "
		xStr = xStr & "       M_部門.部門CD "
		xStr = xStr & "     , M_部門.部門名称  "
		xStr = xStr & " FROM "
		xStr = xStr & "     M_部門  "
		xStr = xStr & " WHERE "
		xStr = xStr & "     M_部門.企業CD =" & aglngKigyoCd
		xStr = xStr & "     AND M_部門.終了日付  > '" & Date & "'"
		xStr = xStr & " UNION  "
		xStr = xStr & " SELECT "
		xStr = xStr & "       M_部門別売上設定.部門CD "
		xStr = xStr & "     , M_部門.部門名称  "
		xStr = xStr & " FROM "
		xStr = xStr & "     M_部門別売上設定  "
		xStr = xStr & "     LEFT JOIN M_部門  "
		xStr = xStr & "         ON M_部門.企業CD = M_部門別売上設定.企業CD  "
		xStr = xStr & "         AND M_部門.部門CD = M_部門別売上設定.部門CD  "
		xStr = xStr & " WHERE "
		xStr = xStr & "     M_部門別売上設定.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
		xStr = xStr & " ORDER BY "
		xStr = xStr & "     部門CD "

		'検索データの取得
		agblnResultFlg = cfMkArraySearchData(xStr,agintBumonxCnt,agstrBumonxData,True)
		
		select case agblnResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'	call asDisplayMsg(1)
		'	exit sub
		case SQL_NG
		'Dbエラー時処理
		call csOutputLogTxt(Err.Number, "asMeisaiHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
		end select
	end if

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
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態コード</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintGyotaiCd %></label>
						<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>"></td></tr>
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrGyotaiNm %></label>
						<input type="hidden" name="hidGyotaiNm" value="<% = agstrGyotaiNm %>"></td></tr>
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

				<% if agblnBumonxDp = True then %>
				
					<tr>  
						<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
							<font color="white">部門</font></td>
						<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
							<select size="1" id="BumonxList" name="selBumonxCd" style="WIDTH:215px">
	<%
						call csMakeList(agstrBumonxData,0,1,agintBumonxCd,false,agintBumonxCnt)
	%>
							</select>
							<input type="hidden" name="hidBumonxNm" value="<% = agstrBumonxNm %>"></td></tr>
				<% end if %>	
				<tr>  
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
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
						
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="ClickKoushin()" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="ClickDelete()" id="button2" name="btnDelete" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td></tr>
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
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
'HTML作成

	'M_業態検索
	'ｾﾚｸﾄﾎﾞｯｸｽのデータ取得SQL（業態名称）
	xStr = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 業態CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agintGyotaiCnt,agstrGyotaiData,True)
		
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
	'ｾﾚｸﾄﾎﾞｯｸｽのデータ取得SQL（ﾒﾆｭｰｸﾞﾙｰﾌﾟ）
	xStr = "SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,業態CD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " ORDER BY 業態CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD"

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
	
	if agblnBumonxDp = True then 
		'ｾﾚｸﾄﾎﾞｯｸｽのデータ取得SQL(部門）
		xStr = "SELECT 部門CD,部門名称 FROM M_部門 WHERE 企業CD = " & aglngKigyoCd
		xStr = xStr & " AND M_部門.終了日付 > '" & Date & "'"
		xStr = xStr & " GROUP BY 部門CD,部門名称 ORDER BY 部門CD"

		'検索データの取得
		agblnResultFlg = cfMkArraySearchData(xStr,agintBumonxCnt,agstrBumonxData,True)
		
		select case agblnResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'	call asDisplayMsg(1)
		'	exit sub
		case SQL_NG
		'Dbエラー時処理
		call csOutputLogTxt(Err.Number, "asMeisaiHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
		end select
	end if
	
	cgstrSecondValueNm	= "valMenuGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtMenuGroup"								'ﾒﾆｭｰｸﾞﾙｰﾌﾟリストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMenuGroup"							'ﾒﾆｭｰｸﾞﾙｰﾌﾟリスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrGyotaiData,cgintFirst)					'配列セット(業態)
	call csMoveArray(agstrGroupData,cgintSecond)					'配列セット(ﾒﾆｭｰｸﾞﾙｰﾌﾟ)
	call csMakeSecondArray(agblnResultFlg,agintGyotaiCnt,0,2,0,1)	'Java配列セット
	call csChgSecondListValue

    'M_販売チャネル　データ取得
    if cfGetHanbaichData(aglngKigyoCd,agintHanbaichTotalData,agstrHanbaichData) = false then
    exit sub
    end if

	call asHTML_HEADDER

%>
	<body OnLoad="frmKakunin.selGyotaiCd.focus();csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintGroupCd%>',false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">業態名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="selGyotaiCd" style="WIDTH:215px" onchange="csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selGyotaiCd.selectedIndex,null,false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);">
<%
					call csMakeList(agstrGyotaiData,0,1,agintGyotaiCd,false,agintGyotaiCnt)
%>
						</select>
						<input type="hidden" name="hidGyotaiNm" value="<%= agstrGyotaiNM %>"></td></tr>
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

				<% if agblnBumonxDp = True then %>
				<tr>  
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">部門</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="BumonxList" name="selBumonxCd" style="WIDTH:215px">
					
				<% call csMakeList(agstrBumonxData,0,1,agintBumonxCd,false,agintBumonxCnt) %>
						</select>
						<input type="hidden" name="hidBumonxNm" value="<%= agstrBumonxNm %>"></td></tr>
				<% end if %>
                <tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">販売チャネル</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HanbaichList" name="selHanbaichCd" style="WIDTH:215px">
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
						
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick= "ClickTouroku()" id="button1" name="btnTouroku"></td>
					<td NOWRAP align="center">
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();csChgSecondListValue(frmKakunin.selGroupCd,frmKakunin.selGyotaiCd.selectedIndex,'<%=agintGroupCd%>',false,false,valMenuGroup,txtMenuGroup,cntMenuGroup);"></td></tr>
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
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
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
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = "  & agintGroupCd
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
	xStr ="SELECT ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(販売チャネルCD ,0) AS 販売チャネルCD,ﾕｰｻﾞID,更新日付 FROM VM_ﾒﾆｭｰ部門_項目追加 "
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
	else	
		if objRS.EOF then
			'データがすでに削除さている時の処理
			call asDisplayMsg(2)	
		else
			'データ更新
			'objRS("ﾒﾆｭｰ部門名称") = agstrBumonNm
			'objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD") = agintGroupCd 
			'objRS("販売チャネルCD") = agintHanbaichCd
			'objRS("ﾕｰｻﾞID") = Session("LogonID")
			'objRS("更新日付") = cfSetDatetime() 
			'objRS.Update 
			
			objConn.BeginTrans	'トランザクション開始
			
			'M_ﾒﾆｭｰ部門
			xStr = " UPDATE M_ﾒﾆｭｰ部門 SET" & _
				   " ﾒﾆｭｰ部門名称 = '" & agstrBumonNm & "'" & _
				   ",ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintGroupCd & _
				   ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
				   ",更新日付 = '" & cfSetDatetime() & "'" & _
				   " WHERE 企業CD = " & aglngKigyoCd & _
				   " AND 業態CD = " & agintGyotaiCd & _
				   " AND ﾒﾆｭｰ部門CD = " & agintBumonCd	
			
			'SQL実行
			objConn.EXECUTE xStr,apintRecCont
			
			'ログの発行
			if err<>0 then
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
			
			'M_ﾒﾆｭｰ部門_販売チャネル
			xStr = " MERGE INTO M_ﾒﾆｭｰ部門_販売チャネル AS A " & _
                   "    USING " & _
                   "    (SELECT " & _
                   "         " & aglngKigyoCd & " AS 企業CD " & _
                   "        ," & agintGyotaiCd & " AS 業態CD " & _
                   "        ," & agintBumonCd & " AS ﾒﾆｭｰ部門CD " & _
                   "        ," & agintHanbaichCd & " AS 販売チャネルCD " & _
                   "        ,'" & Session("LogonID") & "' AS ﾕｰｻﾞID "& _
                   "        ,'" & cfSetDatetime() & "' AS 更新日付 " & _
                   "    ) AS B " & _
                   "    ON " & _
                   "    ( " & _
                   "       A.企業CD = B.企業CD " & _
                   "       AND A.業態CD = B.業態CD " & _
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
                   "            , 業態CD " & _
                   "            , ﾒﾆｭｰ部門CD " & _
                   "            , 販売チャネルCD " & _
                   "            , ﾕｰｻﾞID " & _
                   "            , 更新日付 " & _
                   "        ) " & _
                   "        VALUES " & _
                   "        ( " & _
                   "             B.企業CD " & _
                   "            ,B.業態CD " & _
                   "            ,B.ﾒﾆｭｰ部門CD " & _
                   "            ,B.販売チャネルCD " & _
                   "            ,B.ﾕｰｻﾞID " & _
                   "            ,B.更新日付 " & _
                   "        ); "
			
			'SQL実行
			objConn.EXECUTE xStr,apintRecCont
			
			'ログの発行
			if err<>0 then
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if

			if agblnBumonxDp =True then
				xStr =" DELETE FROM M_部門別売上設定"
				xStr = xStr & " WHERE M_部門別売上設定.企業CD = " & aglngKigyoCd
				xStr = xStr & " AND M_部門別売上設定.業態CD = " & agintGyotaiCd
				xStr = xStr & " AND M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
		
				'SQL実行
				objConn.EXECUTE xStr,apintRecCont
				
				'ログの発行
				if err<>0 then
					call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
					call asDisplayMsg(99)
					objConn.RollbackTrans 'ロールバック
					exit sub
				else
					CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				end if
		
		 
				xStr =" INSERT INTO M_部門別売上設定 (企業CD,業態CD,ﾒﾆｭｰ部門CD,部門CD,ﾕｰｻﾞID,更新日付)"
				xStr = xStr & "VALUES (" & aglngKigyoCd & "," & agintGyotaiCd & "," & agintBumonCd 
				xStr = xStr & "," & agintBumonxCd & ",'" & Session("LogonID") & "'"
				xStr = xStr & ",'" & cfSetDatetime() & "'" & ")"
		
				'SQL実行
				objConn.EXECUTE xStr,apintRecCont
			end if
			

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				objConn.CommitTrans 'コミット
				call asDisplayMsg(6)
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
	dim xTemp

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	objConn.BeginTrans	'トランザクション開始

	'SQL文作成(M_ﾒﾆｭｰ部門)
	xStr ="DELETE FROM M_ﾒﾆｭｰ部門 WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'データ削除
	objConn.EXECUTE xStr,apintRecCont
	
	'ログの発行
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	'SQL文作成(M_ﾒﾆｭｰ部門_販売チャネル)
	xStr ="DELETE FROM M_ﾒﾆｭｰ部門_販売チャネル WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	'データ削除
	objConn.EXECUTE xStr,apintRecCont
	
	'ログの発行
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	xStr =" DELETE FROM M_部門別売上設定"
	xStr = xStr & " WHERE M_部門別売上設定.企業CD = " & aglngKigyoCd
	xStr = xStr & " AND M_部門別売上設定.業態CD = " & agintGyotaiCd
	xStr = xStr & " AND M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
	
	'SQL実行(データ削除)
	objConn.EXECUTE xStr,apintRecCont
		
	'ログの発行
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asDelHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		objConn.RollbackTrans 'ロールバック
		exit sub
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)	
		objConn.CommitTrans 'コミット
		call asDisplayMsg(5)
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
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'*            : Rev 13.7.18 部門追加対応(アイビー) by 森川
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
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
	'M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ存在チェック
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ﾒﾆｭｰｸﾞﾙｰﾌﾟ "
	xStr = xStr & "WHERE 企業CD = " & aglngKigyoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = "  & agintGroupCd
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
	xStr ="SELECT ﾒﾆｭｰ部門CD FROM M_ﾒﾆｭｰ部門" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 業態CD = " & agintGyotaiCd  & " AND ﾒﾆｭｰ部門CD = " & agintBumonCd

	objRS.Open xStr,objConn

	if err<>0 then
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
	else	
		if not(objRS.EOF) then
			call asDisplayMsg(3)
			'データベース接続解除
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	objRS.Close
	
	xStr ="SELECT 企業CD,業態CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ISNULL(販売チャネルCD ,0) AS 販売チャネルCD,ﾕｰｻﾞID,更新日付 FROM VM_ﾒﾆｭｰ部門_項目追加 M_ﾒﾆｭｰ部門"

	objRS.Open xStr,objConn,3,3
	
	if err<>0 then
		call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		exit sub
	else	
		'データ登録
		'objRS.AddNew 
		'objRS("企業CD") = aglngKigyoCd
		'objRS("業態CD") = agintGyotaiCd
		'objRS("ﾒﾆｭｰ部門CD") = agintBumonCd
		'objRS("ﾒﾆｭｰ部門名称") = agstrBumonNm
		'objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟCD") = agintGroupCd 
        'objRS("販売チャネルCD") = agintHanbaichCd
		'objRS("ﾕｰｻﾞID") = Session("LogonID")
		'objRS("更新日付") = cfSetDatetime() 
		'objRS.Update
		'call asDisplayMsg(4)
		
		objConn.BeginTrans	'トランザクション開始
		
		'SQL実行(M_ﾒﾆｭｰ部門)
		xStr=" INSERT INTO M_ﾒﾆｭｰ部門 (企業CD,業態CD,ﾒﾆｭｰ部門CD,ﾒﾆｭｰ部門名称," & _
			 " ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
			 "," & agintGyotaiCd & "," & agintBumonCd & ",'" & agstrBumonNm & "'" & _
			 ",'" & agintGroupCd & "','" & Session("LogonID") & "'" & _
			 ",'" & cfSetDatetime() & "'" & ")"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		'ログの発行
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
			call asDisplayMsg(99)
			objConn.RollbackTrans 'ロールバック
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		'SQL実行(M_ﾒﾆｭｰ部門_販売チャネル)
		xStr=" INSERT INTO M_ﾒﾆｭｰ部門_販売チャネル (企業CD,業態CD,ﾒﾆｭｰ部門CD," & _
			 " 販売チャネルCD,ﾕｰｻﾞID,更新日付) VALUES ( " & aglngKigyoCd & _
			 "," & agintGyotaiCd & "," & agintBumonCd & _
			 "," & agintHanbaichCd & ",'" & Session("LogonID") & "'" & _
			 ",'" & cfSetDatetime() & "'" & ")"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		'ログの発行
		if err<>0 then
			call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
			call asDisplayMsg(99)
			objConn.RollbackTrans 'ロールバック
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		end if
		
		if agblnBumonxDp = True then
			xStr =" DELETE FROM M_部門別売上設定"
			xStr = xStr & " WHERE M_部門別売上設定.企業CD = " & aglngKigyoCd
			xStr = xStr & " AND M_部門別売上設定.業態CD = " & agintGyotaiCd
			xStr = xStr & " AND M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
		
			'SQL実行
			objConn.EXECUTE xStr,apintRecCont
			
			'ログの発行
			if err<>0 then
				call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
				call asDisplayMsg(99)
				objConn.RollbackTrans 'ロールバック
				exit sub
			else
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			end if
		
		 
			xStr =" INSERT INTO M_部門別売上設定 (企業CD,業態CD,ﾒﾆｭｰ部門CD,部門CD,ﾕｰｻﾞID,更新日付)"
			xStr = xStr & "VALUES (" & aglngKigyoCd & "," & agintGyotaiCd & "," & agintBumonCd 
			xStr = xStr & "," & agintBumonxCd & ",'" & Session("LogonID") & "'"
			xStr = xStr & ",'" & cfSetDatetime() & "'" & ")"
		
			'SQL実行
			objConn.EXECUTE xStr,apintRecCont
			
			
		end if
		
			
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			call csOutputLogTxt(Err.Number, "asTourokuHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
			objConn.RollbackTrans 'ロールバック
			exit sub
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			objConn.CommitTrans 'コミット
			call asDisplayMsg(4)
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
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : Rev 23.4.3 V2A9-293 販売チャネル別利益管理機能の作成について  by 白水
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "業態コード「" & agintGyotaiCd & "」は、他のユーザによりデータが削除されています"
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
					<input type="hidden" name="selGyotaiCd" value="<% = agintGyotaiCd %>">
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

<%
function afDispBumonx(apintMode)
'************************************************************************
'*  関数名　　: afDispBumonx() 
'*  機能概要　: 部門ｾﾚｸﾄﾎﾞｯｸｽの表示設定
'*  引数　　　: apintMode 削除(=7),新規(=8),更新(=9)
'*  戻り値　　: True 表示, False 非表示, SQL_NG 異常終了
'*  備考　　　:
'*  更新履歴　: Rev 13.7.18 部門追加対応(アイビー) by 森川
'************************************************************************
on error resume next

	afDispBumonx = False
	
	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit function
	end if
	
	'M_在庫コントロールチェック
	xStr = "SELECT 部門別売上使用区分 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND 部門別売上使用区分 = 1"
	objRS.Open xStr,objConn
	
	'Dbエラー時処理
	if err<>0 then
		call csOutputLogTxt(Err.Number, "afDispBumonx(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		afDispBumonx = SQL_NG
		exit function
	end if
	
	'データ無し処理
	if objRS.EOF then	
		objRS.close
		exit function
	end if
	
	objRS.close	
	
	'部門別売上使用区分を使用する場合
			
	'M_部門 SQL
	xStr = ""
	xStr = xStr & " SELECT "
	xStr = xStr & "       M_部門.部門CD "
	xStr = xStr & "     , M_部門.部門名称  "
	xStr = xStr & " FROM "
	xStr = xStr & "     M_部門  "
	xStr = xStr & " WHERE "
	xStr = xStr & "     M_部門.企業CD =" & aglngKigyoCd
	xStr = xStr & "     AND M_部門.終了日付  > '" & Date & "'"
	'更新時
	if apintMode = 0 or apintMode = 1 or apintMode = 7 or apintMode = 9 then
		xStr = xStr & " UNION  "
		xStr = xStr & " SELECT "
		xStr = xStr & "       M_部門別売上設定.部門CD "
		xStr = xStr & "     , M_部門.部門名称  "
		xStr = xStr & " FROM "
		xStr = xStr & "     M_部門別売上設定  "
		xStr = xStr & "     LEFT JOIN M_部門  "
		xStr = xStr & "         ON M_部門.企業CD = M_部門別売上設定.企業CD  "
		xStr = xStr & "         AND M_部門.部門CD = M_部門別売上設定.部門CD  "
		xStr = xStr & " WHERE "
		xStr = xStr & "     M_部門別売上設定.企業CD = " & aglngKigyoCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.業態CD = " & agintGyotaiCd
		xStr = xStr & " AND "
		xStr = xStr & " 	M_部門別売上設定.ﾒﾆｭｰ部門CD = " & agintBumonCd
	end if
	xStr = xStr & " ORDER BY "
	xStr = xStr & "     部門CD "

			
	'SQL実行
	objRs.Open xStr,objConn
			
	'Dbエラー時処理
	if err<>0 then
		call csOutputLogTxt(Err.Number, "afDispBumonx(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf290")
		call asDisplayMsg(99)
		afDispBumonx = SQL_NG
		exit function
	end if
	
	'データ無し処理
	if objRS.EOF then
		objRS.close	
		'データベース接続解除
		call cfCloseDatabase
		exit function		
	end if
	
	'データ在り処理
	afDispBumonx = True
					
	objRS.close
	'データベース接続解除
	call cfCloseDatabase
		
		
			
End function

%>