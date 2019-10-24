<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名   : list.asp
'*  版数     : 001
'*  機能概要   : 業態および店舗名の検索画面を作成
'*  備考     :
'*  更新履歴   : 2002/07/31 Ver 001 版数を001とする  by 柴田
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
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//-->
</script>
</head>
 
<%

    Call asMain
    
Sub asMain()

    '変数の宣言
    dim aglngKigyoCd       '企業CD
    dim aglngTenpoCd       '店舗CD
    dim aglngGTotalData    '検索結果(業態)レコード数
    dim agstrGTblData()    '検索結果(業態)格納配列
    dim aglngTotalData     '検索結果(店舗)レコード数
    dim agstrTblData()     '検索結果(店舗)格納配列
    dim agstrResultFlg     '検索結果(業態)Flg1
    dim agstrResultFlg2    '検索結果(店舗)Flg2

   'セッションの値設定
	call cfSessionSet
	'セッションチェック
	if not cfSessionChk then exit sub

     aglngKigyoCd = Session("wk_ComCD")
     aglngTenpoCd = Session("wk_BrcCD")

   'HTML作成
   Call cfConnectDatabase
 
   xStr="Select 業態CD,業態名称 from M_業態 where 企業CD= " & aglngKigyoCd 
   xStr= xStr & " order by 業態CD"
	
	agstrResultFlg = cfMkArraySearchData(xStr,aglngGTotalData,agstrGTblData,true)
		
	select case agstrResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		'検索データ総数設定
		call asDisplayMsg(1)
		exit sub
	case SQL_NG
	'データベースエラー
		'検索データ総数
		call asDisplayMsg(99)
		exit sub
		end select
		
       xStr ="Select 業態CD,店舗CD,店舗名称 from M_店舗 where 企業CD= "& aglngKigyoCd &" and 店舗区分 = 0" 
       xStr=xStr & " order by 業態CD,店舗CD"

       
       call cfConnectDatabase
       
        agstrResultFlg2 = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,true) 
        
		select case agstrResultFlg2
		case SQL_DATA_NONE
		'データ無し処理
		'検索データ総数設定
			call asDisplayMsg(1)
			exit sub
		case SQL_NG
		'データベースエラー
			'検索データ総数
			call asDisplayMsg(99)
			exit sub
		end select

     cgstrSecondValueNm = "sValueNm"
     cgstrSecondTextNm = "sTextNm"
     cgstrSecondCountNM = "sCountNm"
     Call csMoveArray(agstrGTblData,cgintFirst)
     Call csMovearray(agstrTblData,cgintSecond)
     Call csMakeSecondArray(agstrResultFlg2,aglngGTotalData,0,0,1,2)
     Call csChgSecondListValue


%>

	<body onload="frmCommand.submit();csChgSecondListValue(frmKakunin.hidTenpoCd,frmKakunin.hidGyotaiCd.selectedIndex,null,true,true,sValueNm,sTextNm,sCountNm,null,true);">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
             <form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">業態</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
					 <select size="1" name="hidGyotaiCd" style="width:200" onchange="csChgSecondListValue(frmKakunin.hidTenpoCd,frmKakunin.hidGyotaiCd.selectedIndex,null,true,true,sValueNm,sTextNm,sCountNm,null,true);">
	           <%
			          call csMakeList(agstrGTblData,0,1,0,true,aglngGtotalData)
			        %>
			         </select></tr>
			    <tr>
			    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
                     <select size="1" name="hidTenpoCd" style="width:200"></select></td></tr>
				</table>
				</table></td></tr>			 
		    </form>	
		</table>
		<form action="command.asp" method="POST" name="frmCommand" target="fraCommand">
		<input type="hidden" name="hidCommandPhase" value="0"></form>		
	</body>
	</html>

<%
End sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名  : asDisplayMsg() 
'*  版数   : 001
'*  機能概要 : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数   : apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値  : 無し
'*  備考   :
'*  更新履歴 : 2001/08/31 Ver 001 版数を001とする  by 柴田
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
	    apstrMsg = "検索データがありません"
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
				</center></td></tr>
		</table>
	</body>
	</html>
	<%
End sub
%>