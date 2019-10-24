<%@ Language=VBScript %><% Option Explicit %>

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
'*  機能概要　　　: メニュー分類マスタの明細画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2006/05/10 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************

	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agblnResultFlg			'検索結果フラグ
	Dim agintIndex	
	
	Dim aglngKigyoCd			'企業CD
	
	Dim apArrayDaibunruiMData()	'大分類用配列
	Dim apArrayChubunruiMData()	'中分類用配列
	Dim apDaibunruiDataCnt	'大分類用配列数
	Dim apChubunruiDataCnt	'中分類用配列数
	Dim apDaiBunruiCd			'大分類CD
	Dim apChuBunruiCd			'中分類CD
	
	Dim apStrShokuzaiCd		'食材CD
	Dim apStrShokuzaiNm		'食材略称
	Dim apStrShokuZaiKana	'食材ｶﾅ名称
	Dim apLngDaiBunruiCd	'大分類CD
	Dim apLngChuBunruiCd	'中分類CD
	Dim apLngChoriCd		'調理単位CD
	Dim apLngStandardPrice	'標準単価

	Dim aglngMenuBunruiKubn
	Dim aglngMenuBunruiCd
	Dim aglngMenuBunruiNm
	
	Dim agintPhase			 'ﾌｪｰｽﾞ
	
	'メイン
	call asMain
%>

<%
sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub

	'ﾌｨｰﾙﾄﾞ設定
	aglngKigyoCd = Session("wk_ComCD")					'企業CD

	apStrShokuzaiCd = Request("txtShokuzaicd")			'食材CD
	apStrShokuzaiNm = Request("txtShokuzaiNm")			'食材略称
	apStrShokuZaiKana = Request("txtShokuzaiKana")		'食材ｶﾅ名称
	apLngDaiBunruiCd = Request("selDaiBunrui")			'大分類CD
	apLngChuBunruiCd = Request("selChuBunrui")			'中分類CD
	apLngChoriCd = Request("selChoriCd")				'調理単位
	apLngStandardPrice = Request("txtStandardPrice")	'標準単価
	
	'フェイズ設定
	agintPhase = Request("hidPhase")

	select Case agintPhase
	Case 0
	'明細表示
		call asGetMeisai
	Case 1
	'更新キャンセル時表示
		call asMeisaiHTML
	Case 2
	'新規登録
		call asShinkiHTML
	Case 3
	'登録キャンセル時表示
		call asShinkiHTML	
	Case 4
	'複写登録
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
	case 10
	'ｱｯﾌﾟﾛｰﾄﾞ
		call asUpLoad
		exit sub
	End select
	End sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  版数　　　: 001
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/06/30 Ver 001 版数を001とする  by T.Tanaka
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr = " SELECT 基本食材CD, 食材略称, 食材ｶﾅ名称, 大分類CD" & _
		   " , 中分類CD, 調理単位CD, 標準単価" & _
		   " FROM M_基本食材" & _ 
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"

'Response.Write xStr'★
'Response.End	
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'データがすでに削除されている時の処理
	%>
		<html>
		<head>
		<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
		<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
		<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
		</head>
	
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red"><strong>食材コード「<% = apStrShokuzaiCd %>」は、データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
	else
		apStrShokuzaiCd = objRS("基本食材CD")
		apStrShokuzaiNm = objRS("食材略称")
		apStrShokuZaiKana = objRS("食材ｶﾅ名称")
		apLngDaiBunruiCd = objRS("大分類CD")
		apLngChuBunruiCd = objRS("中分類CD")
		apLngChoriCd = objRS("調理単位CD")
		apLngStandardPrice = objRS("標準単価")
		
		call asMeisaiHTML
	end if
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  版数　　　: 001
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
Dim xIndx
Dim apstrEnable
	
if (asCreateComboSQL=false) then exit sub	
	
	'HTML作成
	call asHTML_HEADDER
'2006/05/19 Ver 6.5.10 by T.Yoshimura----BEGIN
'	if cstr(Session("ComType"))=CON_ASPIT then
'		apstrEnable=""
'	else
'		apstrEnable="disabled"
'	end if
	apstrEnable=""
'2006/05/19 Ver 6.5.10 by T.Yoshimura----END
%>

	<body OnLoad="frmKakunin.txtShokuzaiNm.focus();csChgSecondListValue(frmKakunin.selChuBunrui,frmKakunin.selDaiBunrui.selectedIndex,'<%=apLngChuBunruiCd%>',true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="450px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
				    <td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材コード</font></td>
				    <td noWrap height="28px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = apStrShokuzaiCd %></label>
						<input type="hidden" name="txtShokuzaicd" value="<% = apStrShokuzaiCd %>"  onblur="afToHankaku();"></td></tr>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材略称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtShokuzaiNm" value="<% = apStrShokuzaiNm  %>" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材ｶﾅ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtShokuzaiKana" value="<% = apStrShokuZaiKana  %>" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></TR>
				<TR>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>" ><font color="white">大分類</font></td>
						<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idDaiBunrui" name="selDaiBunrui" style="WIDTH:50%" onchange="csChgSecondListValue(frmKakunin.selChuBunrui,frmKakunin.selDaiBunrui.selectedIndex,'<%=apLngDaiBunruiCd%>',true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);">>
					<%
					'xStr = " SELECT 大分類CD,大分類名称 FROM M_大分類" & _
					'	   " WHERE 企業CD = " & aglngKigyoCd & _
					'	   " ORDER BY 大分類CD"

						'検索データの取得
					'	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apArrayDaibunruiMData,True)
					'	select case agintResultFlg
					'		case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
					'			call asDisplayMsg(1)
					'			exit sub
					'		case SQL_NG
							'DBエラー時処理
					'			exit sub
					'		case else
								If apLngDaiBunruiCd = "" Then apLngDaiBunruiCd = "NOSELECT"
								Call csMakeList(apArrayDaibunruiMData,0,1,apLngDaiBunruiCd,true,apDaibunruiDataCnt)
					'	end select
						%>
						</select></td></TR>		
				<TR>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idChuBunrui" name="selChuBunrui" style="WIDTH:50%" >
					<%
					'xStr = " SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類" & _
					'	   " WHERE 企業CD = " & aglngKigyoCd & _
					'	   " ORDER BY 大分類CD,中分類CD"

						'検索データの取得
					'	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apArrayChubunruiMData,True)
					'	select case agintResultFlg
					'		case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
					'			call asDisplayMsg(1)
					'			exit sub
					'		case SQL_NG
							'DBエラー時処理
					'			exit sub
					'		case else
					'			If apLngChuBunruiCd = "" Then apLngChuBunruiCd = "NOSELECT"
					'			Call csMakeList(apArrayChubunruiMData,1,2,apLngChuBunruiCd,true,aglngTotalData)
					'	end select
						%>
						</select></td></TR>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調理単位</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idChoriCd" name="selChoriCd" style="WIDTH:70px">
					<%
					xStr = " SELECT 単位CD,単位名称 FROM M_単位" & _
						   " ORDER BY 単位CD"

						'検索データの取得
						agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,True)
						select case agintResultFlg
							case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
								call asDisplayMsg(1)
								exit sub
							case SQL_NG
							'DBエラー時処理
								exit sub
							case else
								If apLngChoriCd = "" Then apLngChoriCd = "0"
								Call csMakeList(agstrTblData,0,1,apLngChoriCd,False,aglngTotalData)
						end select
						%>
						</select></td></tr>
				<TR>		
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準単価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtStandardPrice" value="<% = apLngStandardPrice %>" style="HEIGHT: 22px; WIDTH: 80px" maxlength="10" style="text-align:right" onblur="afToHankaku();"> 円
				</table>
				<p>
				<table align="center" border="0" cellPadding="1" cellSpacing="1" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkKakunin()){frmKakunin.hidPhase.value=9;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();afReset('<% =apLngChuBunruiCd %>');"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=7; frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;frmKakunin.submit();" id="button2" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</body>
	</html>
<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 001
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by t.tanaka
'************************************************************************
Dim xIndx

if (asCreateComboSQL=false) then exit sub
If apLngChuBunruiCd = "" Then apLngChuBunruiCd = "NOSELECT"

'HTML作成
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.txtShokuzaicd.focus();csChgSecondListValue(frmKakunin.selChuBunrui,frmKakunin.selDaiBunrui.selectedIndex,'<%=apLngDaiBunruiCd%>',true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);">
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="450px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材コード</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtShokuzaicd" id="idShokuzaicd" value="<% = apStrShokuzaiCd  %>" style="HEIGHT: 22px; WIDTH: 100px" maxlength="13" onblur="afToHankaku();">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材略称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtShokuzaiNm" id="idShokuzaiNm" value="<% = apStrShokuzaiNm  %>" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>    
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">食材ｶﾅ名称</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtShokuzaiKana" value="<% = apStrShokuZaiKana  %>" style="HEIGHT: 22px; WIDTH: 300px" maxlength="50" onblur="afToHankaku();">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td>
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">大分類</font></td>
						<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idDaiBunrui" name="selDaiBunrui" style="WIDTH:50%" onchange="csChgSecondListValue(frmKakunin.selChuBunrui,frmKakunin.selDaiBunrui.selectedIndex,null,true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);">
						<%
						'xStr = " SELECT 大分類CD,大分類名称 FROM M_大分類" & _
						'	   " WHERE 企業CD = " & aglngKigyoCd & _
						'	   " ORDER BY 大分類CD"

						'検索データの取得
						'agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apArrayDaibunruiMData,True)
						'select case agintResultFlg
						'	case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
						'		call asDisplayMsg(1)
						'		exit sub
						'	case SQL_NG
							'DBエラー時処理
						'		exit sub
						'	case else
								If apLngDaiBunruiCd = "" Then apLngDaiBunruiCd = "NOSELECT"
								Call csMakeList(apArrayDaibunruiMData,0,1,apLngDaiBunruiCd,true,apDaibunruiDataCnt)
						'end selecta
						%>
						</select></td>
			
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">中分類</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idChuBunrui" name="selChuBunrui" style="WIDTH:50%">
					<%
					'xStr = " SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類" & _
					'	   " WHERE 企業CD = " & aglngKigyoCd & _
					'	   " ORDER BY 大分類CD,中分類CD"

						'検索データの取得
					'	agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,apArrayChubunruiMData,True)
					'	select case agintResultFlg
					'		case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
					'			call asDisplayMsg(1)
					'			exit sub
					'		case SQL_NG
							'DBエラー時処理
					'			exit sub
					'		case else
					'			If apLngChuBunruiCd = "" Then apLngChuBunruiCd = "NOSELECT"
					'			Call csMakeList(apArrayChubunruiMData,1,2,apLngChuBunruiCd,true,aglngTotalData)
					'	end select
						%>
							</select></td></tr>
						
				<tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">調理単位</font></td>
					<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="idChoriCd" name="selChoriCd" style="WIDTH:70px">
					<%
					xStr = " SELECT 単位CD,単位名称 FROM M_単位" & _
						   " ORDER BY 単位CD"

						'検索データの取得
						agintResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTblData,True)
						select case agintResultFlg
							case SQL_DATA_NONE,SQL_DATA_DEL
							'データ無し処理
								call asDisplayMsg(1)
								exit sub
							case SQL_NG
							'DBエラー時処理
								exit sub
							case else
								If apLngChoriCd = "" Then apLngChoriCd = "0"
								Call csMakeList(agstrTblData,0,1,apLngChoriCd,False,aglngTotalData)
						end select
					%>
						</select></td><tr>
					<td bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">標準単価</font></td>
					<td noWrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="txtStandardPrice" value="<% = apLngStandardPrice %>" style="HEIGHT: 22px; WIDTH: 80px" style="text-align:right" maxlength="10" onblur="afToHankaku();"> 円
				</table>
				
				<p>
				<table align="center" border="0" cellPadding="1" cellSpacing="1" width="340px">
				<tr align="center">
					<td>
						<input type="button" value="登録" name="txt" style="HEIGHT: 25px; WIDTH: 110px" onclick="frmKakunin.hidPhase.value=9;
								 if (afChkShinki()){frmKakunin.hidPhase.value=8;frmKakunin.submit();}" id="button1" name="button1"></td>
					<td>
						<input type="button" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1" onclick="reset();afReset('<% =apLngChuBunruiCd %>');"></td></tr>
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
'*  関数名　　: Sub asKoushinHTML() 
'*  版数　　　: 001
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
dim xTemp
	Dim apintRecCont	'更新レコード件数
on error resume next

	'企業マスタ内データ存在チェック
	xStr ="SELECT 企業CD FROM M_企業" & _
		  " WHERE 企業CD = " & Session("WK_ComCD") 
	
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = " SELECT 基本食材CD,食材略称 FROM M_基本食材" & _ 
		   " WHERE 企業CD = " & Session("WK_ComCD") & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"

	objRS.Open xStr,objConn,3,3
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	if objRS.EOF then
		'データがすでに削除されている時の処理
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>食材コード「<% = apStrShokuzaiCd %>」は、<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
		If apStrShokuzaiNm = "" Then apStrShokuzaiNm = "NULL"
'		If apStrShokuZaiKana = "" Then apStrShokuZaiKana = "NULL"
		If apLngDaiBunruiCd = "NOSELECT" Then apLngDaiBunruiCd = 0
		If apLngChuBunruiCd = "NOSELECT" Then apLngChuBunruiCd = 0
		If apLngChoriCd = "" Then apLngChoriCd = 0
		If apLngStandardPrice = "" Then apLngStandardPrice = 0

		xStr = "UPDATE M_基本食材" & _
			   " SET 食材略称 = '" & apStrShokuzaiNm & "'" & _
			   " ,食材ｶﾅ名称 = '" & apStrShokuZaiKana  & "'" & _
			   " ,大分類CD = " & apLngDaiBunruiCd & _
			   " ,中分類CD = " & apLngChuBunruiCd  & _
			   " ,調理単位CD = " & apLngChoriCd  & _
			   " ,標準単価 = " & apLngStandardPrice & _ 
			   " ,ﾕｰｻﾞID = '" & Session("LogonID") & "'" & _
			   " ,更新日付 = '" & cfSetDatetime() & "'" & _
			   " WHERE 企業CD = " & Session("WK_ComCD") & _
			   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		else
			CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(6)
		end if
	
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  版数　　　: 001
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
Dim xTemp
Dim xChkResult
Dim apintRecCont	'更新レコード件数

on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr = " DELETE FROM M_基本食材" & _
		   " WHERE 企業CD = " & Session("WK_ComCD") & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"
	
	objConn.execute xStr,apintRecCont

	if err<>0 then
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		'ﾒｯｾｰｼﾞ表示
		call asDisplayMsg(5)
	end if
	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  版数　　　: 001
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
dim xTemp
Dim apintRecCont	'更新レコード件数
on error resume next

	'企業マスタ内データ存在チェック
	xStr ="select 企業CD from M_企業 where 企業CD = " & Session("WK_ComCD") 
	if cfGetSearchData(xStr,xTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr = " SELECT 基本食材CD FROM M_基本食材" & _
		   " WHERE 企業CD = " & Session("WK_ComCD") & _
		   " AND 基本食材CD = '" & apStrShokuzaiCd & "'"

	objRS.Open xStr,objConn
%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	</head>
<%	
	
	if objRS.EOF=false then
		%>
		<body>
			<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red"><strong>食材コード「<% = apStrShokuzaiCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<tr>
					<td width="100px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類区分</font></td>
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="txtShokuzaicd" value="<% = apStrShokuzaiCd %>">
				<input type="submit" value="戻る" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></form></center></td></tr>
			</table>
		</body>
		</html>
		<%
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	end if
	
	objRS.Close

	If apStrShokuzaiNm = "" Then apStrShokuzaiNm = "NULL"
'	If apStrShokuZaiKana = "" Then apStrShokuZaiKana = "NULL"
	If apLngDaiBunruiCd = "NOSELECT" Then apLngDaiBunruiCd = 0
	If apLngChuBunruiCd = "NOSELECT" Then apLngChuBunruiCd = 0
	If apLngChoriCd = "" Then apLngChoriCd = 0
	If apLngStandardPrice = "" Then apLngStandardPrice = 0
	
	xStr = " INSERT INTO M_基本食材 (企業CD, 基本食材CD, 食材略称, 食材ｶﾅ名称, 大分類CD" & _
		   ", 中分類CD, 調理単位CD, 標準単価, ﾕｰｻﾞID, 更新日付)" & _
		   " VALUES (" & Session("WK_ComCD") & ",'" & apStrShokuzaiCd  & "'" & _
		   " ,'" & apStrShokuzaiNm  & "','" & apStrShokuZaiKana  & "'," & apLngDaiBunruiCd & _
		   " ," & apLngChuBunruiCd & "," & apLngChoriCd & "," & apLngStandardPrice & _
		   " ,'" & Session("LogonID") & "','" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	else
		CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(4)
	end if
	
	'データベース接続解除
	call cfCloseDatabase
	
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();

//更新データチェック
function afChkKakunin()
{
	//食材名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtShokuzaiNm","食材略称" %>
	//食材名称文字数チェック
	<% csChkLength "document.frmKakunin.txtShokuzaiNm","50" %>
	//食材ｶﾅ名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtShokuzaiKana","食材ｶﾅ名称" %>
	//食材ｶﾅ名称全角チェック
	if (csFuncChkZenkaku(document.frmKakunin.txtShokuzaiKana)==false){return false};
	//標準単価数値チェック
	<% csIsNumeric "document.frmKakunin.txtStandardPrice" %>
	//標準単価小数点チェック
	<% csIsNumeric2 "document.frmKakunin.txtStandardPrice","6","3" %>
	//標準単価マイナスチェック
	<% csMinusChk "document.frmKakunin.txtStandardPrice" %>
	return true;
}

//新規登録＆複写登録データチェック
function afChkShinki()
{
	//基本食材CDブランクチェック
	<% csIsBlank "document.frmKakunin.txtShokuzaicd","基本食材CD" %>
	//基本食材CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtShokuzaicd" %>
	//食材ｶﾅ名称ブランクチェック
	<% csIsBlank "document.frmKakunin.txtShokuzaiKana","食材ｶﾅ名称" %>
	//食材ｶﾅ名称全角チェック
	if (csFuncChkZenkaku(document.frmKakunin.txtShokuzaicd)==false){return false};
	//ﾒﾆｭｰ分類名称ブランクチェック,ﾒﾆｭｰ分類名称文字数チェック
	if (afChkKakunin()==false){return false};
	if (csFuncChkZenkaku(document.frmKakunin.txtShokuzaiKana)==false){return false};//全角チェック
	//標準単価を全角から半角へ変換
	<% csToHankaku "document.frmKakunin.txtStandardPrice" %>
	//標準単価数値チェック
	<% csIsNumeric "document.frmKakunin.txtStandardPrice" %>
	//標準単価小数点チェック
	<% csIsNumeric2 "document.frmKakunin.txtStandardPrice","6","3" %>
	//標準単価マイナスチェック
	<% csMinusChk "document.frmKakunin.txtStandardPrice" %>
	return true;
}

function afToHankaku()
{
	<% csToHankaku "document.frmKakunin.txtShokuzaicd" %>
	<% csToHankaku "document.frmKakunin.txtStandardPrice" %>
}

function afReset(xChubunri)
{
	csChgSecondListValue(frmKakunin.selChuBunrui,frmKakunin.selDaiBunrui.selectedIndex,xChubunri,true,true,ChuBunruiCd,ChuBunruiNm,ChuBunruiCnt);
}





<% call csFuncChkZenkaku %>
//-->
</script>

<%
end sub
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
'*  更新履歴　: 2006/05/10 Ver 001 版数を001とする  by T.Yoshimura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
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
		<table BORDER="0" CELLSPACING="1" CELLPADDING="1" align="center" height="100%" width="100%">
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


<%
function asCreateComboSQL()
'************************************************************************
'*  関数名      : asCreateComboSQL
'*  版数        : 001
'*  機能概要    : コンボ作成
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2001/01/19 Ver 001 版数を001とする  by 田中
'************************************************************************
	
	asCreateComboSQL= false
	'M_大分類
		
	'SQL文
	xStr = " SELECT 大分類CD,大分類名称 FROM M_大分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 大分類CD"	
		   
	'検索データの取得
	agintResultFlg = cfMkArraySearchData(xStr,apDaibunruiDataCnt,apArrayDaibunruiMData,True)
	
	select case agintResultFlg
	'case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
	'	 call asDisplayMsg(8)
	'	 exit function
	case SQL_NG
	'Dbエラー時処理
		 call asDisplayMsg(99)
		 exit function
	case else	
	'M_中分類
	'SQL文
	xStr = " SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類" & _
		   " WHERE 企業CD = " & aglngKigyoCd & _
		   " ORDER BY 大分類CD,中分類CD"
		   
	'検索データの取得
		agintResultFlg = cfMkArraySearchData(xStr,apChubunruiDataCnt,apArrayChubunruiMData,True)
		select case agintResultFlg
		'case SQL_DATA_NONE,SQL_DATA_DEL
		'データ無し処理
		'	call asDisplayMsg(9)
		'	exit function
		case SQL_NG
		'Dbエラー時処理
			call asDisplayMsg(99)
			exit function
		end select
		
		cgstrSecondValueNm	= "ChuBunruiCd"									'中分類リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "ChuBunruiNm"									'中分類リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "ChuBunruiCnt"								'中分類リスト組織上位毎カウント JAVA格納配列名
		call csMoveArray(apArrayDaibunruiMData,cgintFirst)					'配列セット(大分類)
		call csMoveArray(apArrayChubunruiMData,cgintSecond)					'配列セット(中分類)
		call csMakeSecondArray(agintResultFlg,apDaibunruiDataCnt,0,0,1,2)	'Java配列セット
		call csChgSecondListValue
				
	end select
	asCreateComboSQL=true
End function
%>

<%
Sub asUpLoad()
'************************************************************************
'*  関数名　　: asUpLoad() 
'*  版数　　　: 001
'*  機能概要　: ｱｯﾌﾟﾛｰﾄﾞ用HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/11/30 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apstrDir
Dim apTempDir	

	apTempDir = cfSetDatetime()
	apTempDir = left(apTempDir,4) & Mid(apTempDir,6,2) & Mid(apTempDir,9,2) & Mid(apTempDir,12,2) & Mid(apTempDir,15,2) & right(apTempDir,2)

	'データベース接続
	if not(cfConnectDatabase) then 
		call asDisplayMsg(99)
		exit sub
	end if
	
	xStr = "SELECT ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID=1"
	objRS.Open xStr,objConn,3,3
	
	if objRS.EOF or objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")="" or isnull(objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")) then
		call asDisplayMsg(3)
		'データベース接続解除
		call cfCloseDatabase
		exit sub
	else
		Session("UploadFileSavePath") = objRS("ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ")
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	'アップロードファイル名指定
	Session("UploadFileName") = "kihonsyokuzai"
	
%>
<script language="JavaScript">
//送信ﾌｧｲﾙﾁｪｯｸ
function aschkFileNM(){
	var apFile = document.frmUpLoad.uploadFile1.value;
	var apFileLen = apFile.length;
    var apPathLen = apFile.length - 18;
    var apFileNm = apFile.substring(apPathLen,apFileLen);
    
	if (apFile == ""){
	   alert("ファイル名を入力してください！");
	   return;}
	if (apFileNm != '\\kihonsyokuzai.csv'){
	   alert("ファイル名が<kihonsyokuzai.csv>ではありません！");}
	else{
	   document.frmUpLoad.submit();}
	return;
}
//-->
</script>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
<body>
	<table border="0" width="100%" height="100%">
	<form enctype="multipart/form-data" method="post" id="idUpLoad" name="frmUpLoad" action="../../common/upload.asp">
	 
	<tr><td align="center" valign="center">
		<table border="1" cellspacing="1" cellpadding="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td bgcolor="<% = MASTER_TABLE_TITLE %>" width="100px" nowrap>
				<font color="white">送信ファイル</font></td>
			<td colspan="3" nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="file" name="uploadFile1" style="width:300"></td></tr></table>
			<br>
			<input type="button" value="送　信" style="HEIGHT: 25px; WIDTH: 80px" id="submit1" name="submit1" onclick="aschkFileNM();">
			<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 80px" id="reset1" name="resInput"></td>
		</center>
	</form>
	</td></table>
	</body>
</html>
<%
end sub
%>
