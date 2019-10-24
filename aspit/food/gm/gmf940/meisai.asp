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
'*  版数　　　　　: 001
'*  機能概要　　　: メニューグループマスタの明細表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

	Dim agintIndx 			'カウンタ
	Dim aglngTblData()	    '検索結果格納配列
	Dim agstrtotalCnt		'検索データ総数
	Dim agblnResultFlg		'検索ﾌﾗｸﾞ
	Dim aglngKigyoCd		'企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	Dim agintTenpoCd		'店舗CD
	Dim agintMenuCd		    'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	Dim agstrTenpoNm		'店舗名称
	Dim agstrMenuNm		    'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	dim apintRecCont        'ﾚｺｰﾄﾞ件数
	Dim agstrTenpoKbn       '店舗区分
	Dim agstrUriageKbn      '売上区分
	Dim agintGyotaiCd       '業態CD
	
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
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apintPhase			'ﾌｪｰｽﾞ
	
	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		  '企業コード

	'ﾌｨｰﾙﾄﾞ用変数
	agintTenpoCd = Request("hidTenpoCd")	  '店舗CD
	agintMenuCd = Request("hidMenuCd")  	  'ﾒﾆｭｰｸﾞﾙｰﾌﾟCD
	agstrTenpoNm = Request("hidTenpoNm")	  '店舗名称
	agstrMenuNm = Request("hidMenuNm")	      'ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称
	agstrTenpoKbn = Request("hidTenpoKbn")	  '店舗区分
	agstrUriageKbn = Request("hidUriageKbn")  '売上区分
	agintGyotaiCd = Request("hidGyotaiCd")    '業態CD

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
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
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
	    if(csFuncIsBlank(document.frmKakunin.hidMenuNm,"ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称")==false)
	    {return false};
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称文字数チェック
		if(csFuncChkLength(document.frmKakunin.hidMenuNm,"30")==false)
		{return false};
		return true;
	}
	
	//新規登録＆複写登録データチェック
	function ChkShinki()
	{
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCDブランクチェック
		if(csFuncIsBlank(document.frmKakunin.hidMenuCd,"ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ")==false)
		{return false};
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCDを全角から半角へ変換
		csFuncToHankaku(document.frmKakunin.hidMenuCd);
		//ﾒﾆｭｰｸﾞﾙｰﾌﾟCD数値チェック
		if(csFuncIsCode(document.frmKakunin.hidMenuCd)==false)
		{return false};
		if (ChkKakunin()==false){return false};
		return true;
	}
	
	//売上形態の名称取得
	function afSendData()
	{
	document.frmKakunin.hidUriageNm.value = document.frmKakunin.hidUriageKbn[document.frmKakunin.hidUriageKbn.selectedIndex].text;
	document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text;
	}
		
	//売上形態の名称取得
	function afSendData2()
	{
	document.frmKakunin.hidUriageNm.value = document.frmKakunin.hidUriageKbn[document.frmKakunin.hidUriageKbn.selectedIndex].text;
	}
	//-->
	<% Call csFuncIsBlank
	   Call csFuncToHankaku
	   Call csFuncIsCode
	   Call csFuncChkLength     %>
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
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
			
	'SQL文作成
	xStr ="SELECT M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.店舗CD,M_店舗.店舗名称,M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.売上形態"
	xStr = xStr & " FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約 inner join M_店舗 on M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.店舗CD = M_店舗.店舗CD AND M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.企業CD = M_店舗.企業CD"
	xStr = xStr & " WHERE M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.企業CD = " & aglngKigyoCd 
	xStr = xStr & " AND M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.店舗CD = " & agintTenpoCd & " AND M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約.ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintMenuCd
   	objRS.Open xStr,objConn

	if objRS.EOF then
	'ﾃﾞｰﾀ無し
	 Call asDisplayMsg(1)

	else
	 agstrTenpoNm = objRS("店舗名称")
	 agstrMenuNm = objRS("ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称")
	 agstrUriageKbn = objRS("売上形態")
	 Call asMeisaiHTML

   end if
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
'*  更新履歴　: 2002/08/09 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrEnable
Dim apstrSelected(2)

	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if	

	'HTML作成
	call asHTML_HEADDER
	%>
	<body onLoad="frmKakunin.hidMenuNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="hidTenpoKbn" value="<%= agstrTenpoKbn %>">
				<input type="hidden" name="hidTenpoCd" value="<% = agintTenpoCd %>">
				<input type="hidden" name="hidGyotaiCd" value="<% = agintGyotaiCd %>">
				<table WIDTH="370px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
               <% if agstrTenpoKbn ="1" then %>
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
			   <% end if %>
				<tr>
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agintMenuCd %></label>
						<input type="hidden" name="hidMenuCd" value="<% = agintMenuCd %>"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
					 <input name="hidMenuNm" value="<% = agstrMenuNm %>" style="HEIGHT: 22px; WIDTH:215px" maxlength="30">
					 <img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売上形態</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="hidUriageKbn" style="WIDTH:80px">
						<%
				           erase apstrSelected '配列削除
				           apstrSelected(agstrUriageKbn)="selected"
				         %>
						<option value="0" <%=apstrSelected(0) %>>喫茶</option>
						<option value="1" <%=apstrSelected(1) %>>物販</option></select>
						<input type="hidden" name="hidUriageNm"></td></tr>
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="370px" HEIGHT="26px">
				<tr>
					<td align="center">
						<input type="button" value="更新" name="btnKoushin" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;afSendData2();if (ChkKakunin()){frmKakunin.submit();}" id="button1" name="btnKoushin"></td>
					<td align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resReset"></td>
					<td align="center">
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afSendData2();frmKakunin.hidPhase.value=7;frmKakunin.submit();" id="button2" name="btnDelete" <%'=apstrEnable%>></td>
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
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrSelected(2)

'HTML作成

	'M_店舗検索
	'SQL文
	xStr = "SELECT 店舗CD,店舗名称,業態CD FROM M_店舗 WHERE 企業CD = " & aglngKigyoCd & " and 店舗区分=0"
	xStr = xStr & " ORDER BY 店舗CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,agstrtotalCnt,aglngTblData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit sub
	case SQL_NG
	'Dbエラー時処理
		call asDisplayMsg(99)
		exit sub
	end select

	call asHTML_HEADDER

%>
	<body>
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<input type="hidden" name="hidTenpoKbn" value="<%= agstrTenpoKbn %>">
				<table WIDTH="400px" HEIGHT="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			  <% if agstrTenpoKbn = "1" then %>
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>">
						<font color="white">店舗名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="HyoujiKensuList" name="hidTenpoCd" style="WIDTH:215px">
<%
					call csMakeList(aglngTblData,0,1,agintTenpoCd,false,agstrtotalCnt)
%>
						</select>
			<% end if %>
						<input type="hidden" name="hidTenpoNm" value="<%= agstrTenpoNm %>"></td></tr>
				<tr>
					<td width="100px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟｺｰﾄﾞ</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMenuCd" style="text-align:right" value="<%=agintMenuCd%>" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17px"></td></tr> 
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidMenuNm" style="HEIGHT: 22px; WIDTH:215px" value="<%=agstrMenuNm%>" maxlength="30">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<tr> 
					<td width="110px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売上形態</font></td>
					<td noWrap width="260px" HEIGHT="26px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" name="hidUriageKbn" style="WIDTH:80px">
						<%
				           erase apstrSelected '配列削除
				           apstrSelected(agstrUriageKbn)="selected"
				         %>
						<option value="0" <%=apstrSelected(0) %>selected>喫茶</option>
						<option value="1" <%=apstrSelected(1) %>>物販</option></select>
						<input type="hidden" name="hidUriageNm"></td></tr> 
				</table>
			<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="350px" HEIGHT="26px">
				<tr>
				<% if agstrTenpoKbn = "1" then %>
					<td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;afSendData();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				<% else %>
				    <td NOWRAP align="center">
						<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=8;afSendData2();if (ChkShinki()){frmKakunin.submit();}" id="button1" name="btnTouroku"></td>
				<% end if %>
					<td NOWRAP align="center">
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();"></td></tr>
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
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'業態CDの取得
	xStr = "select 業態CD from M_店舗 where 企業CD = " & aglngKigyoCd &" and 店舗CD ="& agintTenpoCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	   agintGyotaiCd = ""
	else
	   agintGyotaiCd = objRS("業態CD")
	end if
	
	objRS.Close

	'SQL文作成
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約"
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintMenuCd
	
	agblnResultFlg = cfMkArraySearchData(xStr,agstrtotalCnt,aglngTblData,false)

	select case agblnResultFlg
	case SQL_NG
	'ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
	 Call asDisplayMsg(99)
	 
	case SQL_DATA_NONE
	'データがすでに削除さている時の処理
	 Call asDisplayMsg(1)
	 
	case SQL_SUCCESS
	 'データ更新
	 objConn.BeginTrans
	 
	  xStr = " UPDATE M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約 SET" & _
			 " 業態CD = " & agintGyotaiCd &_
			 ",ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称 = '" & agstrMenuNm & "'" & _
			 ",売上形態 = " & agstrUriageKbn &_
			 ",ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
			 ",更新日付 = '" & cfSetDatetime() & "'" & _
			 " WHERE 企業CD = " & aglngKigyoCd & _
			 " AND 店舗CD = " & agintTenpoCd & _
			 " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintMenuCd	
			
			objConn.EXECUTE xStr,apintRecCont

			'HTML作成
			if err<>0 then
			'ﾒｯｾｰｼﾞ表示
			    objConn.RollbackTrans
				CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(99)
			else
			    objConn.CommitTrans
				CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
				call asDisplayMsg(6)
			end if
			
	end select
	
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
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if
	
	objConn.BeginTrans
	
	'SQL文作成
	xStr ="DELETE FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約 WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintMenuCd

	'データ削除
	objConn.execute xStr
	
	if err<>0 then
	    objConn.RollbackTrans
		call asDisplayMsg(99)
	else
	    objConn.CommitTrans	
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
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************

on error resume next

	'データベース接続
	if cfConnectDatabase=false then
		call asDisplayMsg(99)
		exit sub
	end if


	'データ重複チェック
	xStr ="SELECT ﾒﾆｭｰｸﾞﾙｰﾌﾟCD FROM M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約" 
	xStr = xStr & " WHERE 企業CD = " & aglngKigyoCd & " AND 店舗CD = " & agintTenpoCd & " AND ﾒﾆｭｰｸﾞﾙｰﾌﾟCD = " & agintMenuCd	

	agblnResultFlg = cfGetSearchData(xStr,aglngTblData,false)
	
	select case agblnResultFlg
	case SQL_NG
	'ﾃﾞｰﾀﾍﾞｰｽｴﾗｰ
	 call asDisplayMsg(99)
	
	case SQL_SUCCESS
	 call asDisplayMsg(3)	
	
	case SQL_DATA_NONE
    'ﾃﾞｰﾀの登録
	
	'業態CDの取得
	xStr = "select 業態CD from M_店舗 where 企業CD = " & aglngKigyoCd &" and 店舗CD ="& agintTenpoCd
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	   agintGyotaiCd = ""
	else
	   agintGyotaiCd = objRS("業態CD")
	end if
	
	objRS.Close
	
	if err<>0 then
		call asDisplayMsg(99)
	else	
      objConn.BeginTrans

        xStr = "INSERT INTO M_ｻﾝ店舗ﾒﾆｭｰｸﾞﾙｰﾌﾟ予約 ("
	    xStr = xStr & "企業CD,業態CD,店舗CD,ﾒﾆｭｰｸﾞﾙｰﾌﾟCD,ﾒﾆｭｰｸﾞﾙｰﾌﾟ名称,売上形態,ﾕｰｻﾞID,更新日付"
	    xStr = xStr & ") VALUES ("
	    xStr = xStr & aglngKigyoCd & ","
	    xStr = xStr & agintGyotaiCd & ","
	    xStr = xStr & agintTenpoCd & ","
	    xStr = xStr & agintMenuCd & ","
	    xStr = xStr & "'" & agstrMenuNm & "',"
	    xStr = xStr & agstrUriageKbn & ","
	    xStr = xStr & "'" & Session("LogonID") & "',"
	    xStr = xStr & "'" & cfSetDateTime() & "')"
		
		'SQL実行
		objConn.EXECUTE xStr,apintRecCont
		
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
		    objConn.RollbackTrans
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
		    objConn.CommitTrans
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(4)
		end if
    end if
	end select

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
'*  更新履歴　: 2002/08/07 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "メニューグループコード「" & agintMenuCd & "」は、他のユーザによりデータが削除されています"
	case 2
		apstrMsg = "店舗マスタが登録されていません"
	case 3
		apstrMsg = "メニューグループコード「" & agintMenuCd & "」は、すでに登録されています"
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
					<input type="hidden" name="hidTenpoCd" value="<% = Request("hidTenpoCd") %>">
					<input type="hidden" name="hidMenuCd" value="<% = Request("hidMenuCd") %>">
					<input type="hidden" name="hidMenuNm" value="<% = Request("hidMenuNm") %>">
					<input type="hidden" name="hidTenpoKbn" value="<% = agstrTenpoKbn %>">
					<input type="hidden" name="hidUriageKbn" value="<%= Request("hidUriageKbn") %>">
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

