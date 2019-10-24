<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<script Language="JavaScript">
<!--

//企業選択時
function afKigyoChange(xKigyoCd)
{
	for (var i=0;i<frmSearch.selKigyoList.length;i++){
		if (frmSearch.selKigyoList[i].value==xKigyoCd) {
			frmSearch.selKigyoList.selectedIndex = i;
		}
	}
	csChgSecondListValue(frmSearch.selTenpo,frmSearch.selKigyoList.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
}

//店舗選択時
function afTenpoChange(xTenpoCd)
{
	for (var i=0;i<frmSearch.selTenpo.length;i++){
		if (frmSearch.selTenpo[i].value==xTenpoCd) {
			frmSearch.selTenpo.selectedIndex = i;
		}
	}
}

//-->
</script>

</head>

<%
	Dim agKigyoCd
	Dim agTenpoCd
	Dim agFcKigyoCd
	Dim agstrBaseDate
	Dim agstrTenpoKbn
	Dim agstrKigyoData()		'企業検索結果データ
	Dim aglngKigyoCnt			'企業検索データ総数
	Dim agstrKigyoResult		'検索結果フラグ
	Dim agstrTenpoData()		'店舗検索結果データ
	Dim aglngTenpoCnt			'店舗検索データ総数
	Dim agstrTenpoResult		'検索結果フラグ
	Dim xIdx
	Dim agstrKigyoAll
		
	'メイン
	call asMain

    'データベース接続解除
	call cfCloseDatabase

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	agKigyoCd = Request.QueryString("apstrKigyo")
	agTenpoCd = Request.QueryString("selTenpo")
	agFcKigyoCd = Request.QueryString("apstrFcKigyo")
	agstrBaseDate = Request.QueryString("apstrBaseDate")
	agstrTenpoKbn = Request.QueryString("apstrTenpoKbn")
	
	if not asGetData then exit sub
		
	'ジー・ザーの場合
	if CStr(Request("apstrFlg")) <> "3" then
		call csChgSecondListValue
	
		cgstrSecondValueNm	= "valTenpo"						'店舗リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"							'店舗リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"						'企業毎店舗リストカウント JAVA格納配列名
		call csMoveArray(agstrKigyoData,cgintFirst)				'配列セット(企業)
		call csMoveArray(agstrTenpoData,cgintSecond)			'配列セット(店舗)
	
		select case CStr(Request("apstrFlg"))
		case "1" 'ジー機能
			call csMakeSecondArray(agstrTenpoResult,aglngKigyoCnt,0,0,1,2)	'Java配列セット
		case "2" 'ザー機能
			call csMakeSecondArray(agstrTenpoResult,aglngKigyoCnt,2,3,1,2)	'Java配列セット
		end select
	
		For xIdx = 1 to UBound(agstrKigyoData, 2)
			if xIdx = 1 then
				agstrKigyoAll = agstrKigyoData(0,1)
			else
				agstrKigyoAll = agstrKigyoAll & "," & agstrKigyoData(0,xIdx)
			end if
		Next
	end if
	
	'HTML文作成
	%>
	<% if CStr(Request("apstrFlg")) = "3" then %>
		<body bgcolor="papayawhip" onload="afTenpoChange('<%=agTenpoCd%>');">
	<% else %>
		<body onload="csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);afKigyoChange('<%=agFcKigyoCd%>');afTenpoChange('<%=agTenpoCd%>');" 
		bgcolor="papayawhip">	
	<% end if %>
	<form action="body.asp" method="post" name="frmSearch" target="fraBody">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr bgcolor="<% = SUBWIN_TABLE_TITLE %>">
			<td ALIGN="center"><font color="white">従業員選択</font>
			<input type="hidden" name="hidKigyoCd" value="<%=agKigyoCd%>">
			<input type="hidden" name="hidFcKigyoCd" value="<%=agFcKigyoCd%>">
			<input type="hidden" name="hidTenpoCd" value="<%= Request.QueryString("selTenpo")%>">
			<input type="hidden" name="hidFlg" value="<%= Request.QueryString("apstrFlg")%>">
			<input type="hidden" name="hidBaseDate" value="<%= Request.QueryString("apstrBaseDate")%>">
			<input type="hidden" name="hidDate" value="<%= Request.QueryString("apstrDate")%>">
			<input type="hidden" name="hidstrId" value="<%= Request.QueryString("apstrId")%>">
			<input type="hidden" name="hidstrCd" value="<%= Request.QueryString("apstrCd")%>">
			<input type="hidden" name="hidTenpoKbn" value="<%= Request.QueryString("apstrTenpoKbn")%>">
			<input type="hidden" name="selKigyoAll" value="<%=agstrKigyoAll%>">	
			<input type="hidden" name="selKigyoCnt" value="<%=aglngKigyoCnt%>">	
			</td>
		</tr>
	</table>
			
	<table WIDTH="240px" height="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = SUBWIN_TABLE_BORDERCOLOR %>" bordercolordark="<% = SUBWIN_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>" align="center">
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="HyoujiKensuList" name="selHyoujiKensuList" style="WIDTH:45px">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<% 'ジー・ザーの場合のみ「企業」項目表示 %>
		<% if CStr(Request("apstrFlg")) = "3" then %>
		<input type="hidden" name="selKigyoList" value="<%=agKigyoCd%>">
		<% else %>
		<tr height="22">
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<% if CStr(Request("apstrFlg")) = "1" then %>
					<font color="white">企業名(R)</font></td>
				<% else %>
					<font color="white">企業名(E)</font></td>
				<% end if %>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left"
	             onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);">
	<%
			call csMakeList(agstrKigyoData,0,1,null,false,aglngKigyoCnt)
	%>
				</select>
		</td></tr>
		<% end if %>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">店舗</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<select name="selTenpo" size="1" style="width:100%">
				<% call csMakeList(agstrTenpoData,0,1,null,true,aglngTenpoCnt) %>
				</select></td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>">
				<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				<input type="text" name="txtFrom" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
				～
				<input type="text" name="txtTo" style="HEIGHT: 20px; WIDTH: 63px" maxlength="8" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="65px" bgcolor="<% = SUBWIN_TABLE_TITLE %>"><font color="white">名称</font></td>
			<td NOWRAP bgcolor="<% = SUBWIN_TABLE_FIELD %>">
				＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 135px">＊
			</td>
		</tr>
	</table>
	</form>
	</body>
	</html>
<%
end sub
%>

<%
function asGetData() 
'************************************************************************
'*  関数名　　: Sub asGetData() as Boolean
'*  版数　　　: 001
'*  機能概要　: マスタデータ取得
'*  引数　　　: 無し
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　:
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by M.Iiduka
'************************************************************************
Dim apstrSQL 
Dim agstrAllKigyoCd				'全抽出企業データ
Dim agstrAllKigyoTenpoCd        '全抽出店舗データ
Dim xIdx
	
	asGetData = false	'初期化
	
	select case CStr(Request("apstrFlg"))
	case "1"
		'FC企業ﾏｽﾀの取得
		select case cfGetKigyoR(agKigyoCd,agstrBaseDate,agstrTenpoKbn,aglngKigyoCnt,agstrKigyoData,false)
		case SQL_SUCCESS
			'全抽出企業CD格納
			agstrAllKigyoCd = ""
			For xIdx = 0 To aglngKigyoCnt-1
				If CStr(agstrKigyoData(0,xIdx)) <> "0" Then
					If agstrAllKigyoCd <> "" Then
						agstrAllKigyoCd = agstrAllKigyoCd & ","
					End If
					agstrAllKigyoCd = agstrAllKigyoCd & CStr(agstrKigyoData(0,xIdx))
				End If
			Next
		case SQL_DATA_NONE
			call asDisplayMsg(2)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
	
		'店舗M検索(FCジー用)
		select case cfGetTenpoR(agKigyoCd,agstrBaseDate,agstrTenpoKbn,aglngTenpoCnt,agstrTenpoData,false)
		case SQL_SUCCESS
			'全抽出企業CD+店舗CD格納
			agstrAllKigyoTenpoCd = ""
			For xIdx = 0 To aglngTenpoCnt-1
				If CStr(agstrTenpoData(0,xIdx)) <> "0" Then
					If agstrAllKigyoTenpoCd <> "" Then
						agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
					End If
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoData(0,xIdx)),8) & Right("000" & CStr(agstrTenpoData(1,xIdx)),4)
				End If
			Next
			'親子ドロップダウンリスト用配列作成
			cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
			call csMoveArray(agstrKigyoData,cgintFirst)					    '配列セット(企業)
			call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
			call csMakeSecondArray(0,aglngKigyoCnt,0,0,1,2)	                'Java配列セット
		case SQL_DATA_NONE
			call asDisplayMsg(1)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
	
	case "2"
		'FC企業ﾏｽﾀの取得
		select case cfGetKigyoE(agKigyoCd,agstrBaseDate,agstrTenpoKbn,aglngKigyoCnt,agstrKigyoData,false)
		case SQL_SUCCESS
			'全抽出企業CD格納
			agstrAllKigyoCd = ""
			For xIdx = 0 To aglngKigyoCnt-1
				If CStr(agstrKigyoData(0,xIdx)) <> "0" Then
					If agstrAllKigyoCd <> "" Then
						agstrAllKigyoCd = agstrAllKigyoCd & ","
					End If
					agstrAllKigyoCd = agstrAllKigyoCd & CStr(agstrKigyoData(0,xIdx))
				End If
			Next
		case SQL_DATA_NONE
			call asDisplayMsg(2)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
	
		'店舗M検索(FCザー用)
		select case cfGetTenpoE(agKigyoCd,agstrBaseDate,agstrTenpoKbn,aglngTenpoCnt,agstrTenpoData,false)
		case SQL_SUCCESS
			'全抽出企業CD+店舗CD格納
			agstrAllKigyoTenpoCd = ""
			For xIdx = 0 To aglngTenpoCnt-1
				If CStr(agstrTenpoData(0,xIdx)) <> "0" Then
					If agstrAllKigyoTenpoCd <> "" Then
						agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
					End If
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoData(0,xIdx)),8) & Right("000" & CStr(agstrTenpoData(1,xIdx)),4)
				End If
			Next
			'親子ドロップダウンリスト用配列作成
			cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
			cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
			cgstrSecondCountNm	= "cntTenpo"								'店舗リストカウント JAVA格納配列名
			call csMoveArray(agstrKigyoData,cgintFirst)					    '配列セット(企業)
			call csMoveArray(agstrTenpoData,cgintSecond)					'配列セット(店舗)
			call csMakeSecondArray(0,aglngKigyoCnt,2,3,1,2)	                'Java配列セット
		case SQL_DATA_NONE
			call asDisplayMsg(1)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
	
	case "3"
		'店舗M検索(SVR用)
		select case cfGetTenpoSVR(agKigyoCd,SESSION("LogonID"),agstrBaseDate,agstrTenpoKbn,aglngTenpoCnt,agstrTenpoData,false)
		case SQL_SUCCESS
			'全抽出企業CD+店舗CD格納
			agstrAllKigyoTenpoCd = ""
			For xIdx = 0 To aglngTenpoCnt-1
				If CStr(agstrTenpoData(0,xIdx)) <> "0" Then
					If agstrAllKigyoTenpoCd <> "" Then
						agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & ","
					End If
					agstrAllKigyoTenpoCd = agstrAllKigyoTenpoCd & Right("0000000" & CStr(agstrTenpoData(0,xIdx)),8) & Right("000" & CStr(agstrTenpoData(1,xIdx)),4)
				End If
			Next
		case SQL_DATA_NONE
			call asDisplayMsg(1)
			exit function
		case SQL_NG
			call asDisplayMsg(99)
			exit function
		end select
	
	end select

	asGetData = true	'戻値ｾｯﾄ
			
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
'*  更新履歴　: 2010/11/24 Ver 001 版数を001とする  by M.Iiduka
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "店舗マスタが登録されていません"
	case 2
		apstrMsg = "企業マスタが登録されていません"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
end sub
%>