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
'*  ﾌｧｲﾙ名		    : list.asp
'*  機能概要		: 配送基本（締時間）マスタの検索画面を作成
'*  備考			:
'*  更新履歴　　	: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
function KensakuKaishi()
{
	parent.fraList.document.frmSearch.submit();
	parent.fraUpdate.location.href="../null.asp";	
	
}
function asSetCookie(apintKensu)
{
	csSetCookie("DefaultKensu",apintKensu);
}

-->
</script>
</head>

<%

call csSetCookie
	
Dim aglngKigyoCd			'所属企業コード
Dim agstrUserId				'引継ﾕｰｻﾞID
Dim agintTenpo			    '店舗ﾃﾞｰﾀ
Dim agstrTenpoNm		    '店舗
Dim agintHyoujiKensu		'表示件数
Dim agstrCenterMTbl()		'配送センター格納用配列
Dim agintCenterCnt			'配送センター検索数
Dim agbooCenterRes			'配送センター検索結果
Dim agstrPatternMTbl()		'配送センターパターン格納用配列
Dim agintPatternCnt			'配送センターパターン検索数
Dim agbooPatternRes			'配送センターパターン検索結果
Dim agintError				'ｴﾗｰ処理ｺｰﾄﾞ
Dim agstrSessionID
Dim agintKidouFlg			'店舗区分【3:本部 4:店舗】

	'メイン
	call Main

Sub Main()
	Dim apintIndx
	'セッションチェック
	if not cfSessionChk then exit sub
	
	agintKidouFlg = 0			
	aglngKigyoCd = session("wk_comcd")	'企業CD
	agintTenpo   = session("wk_BrcCD")	'店舗CD
	agstrTenpoNm = Session("wk_BrcName")
	
	agintHyoujiKensu = Request("selKensu")
	agstrUserId  = Session("LogonID")
	agstrSessionID = session.SessionID
			
	'本部起動【3:本部 4:店舗】
	agintKidouFlg=Session("wk_ComType")

	'店舗権限確認
	if afChkCenter = false then
		exit sub
	end if

	'検索条件の配送センター取得
	if afGetCenter = false then
		exit sub
	end if

	'検索条件の配送センターパターン取得
	if afGetPattern = false then
		exit sub
	end if

	'本部時のみ親子コンボ作成
	if agintKidouFlg = 3 then
		
		cgstrSecondValueNm	= "valPattern"									'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm	= "txtPattern"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntPattern"									'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(agstrCenterMTbl,cgintFirst)						'配列セット(センター)
		call csMoveArray(agstrPatternMTbl,cgintSecond)						'配列セット(パターン)
		call csMakeSecondArray(agbooPatternRes,agintCenterCnt,0,0,1,2)		'Java配列セット
		call csResetSel
								
		call csChgSecondListValue()
		
	end if

%>
	<body onload="if(<%=cint(agintKidouFlg)%>==3){csChgSecondListValue(
				 frmSearch.selPatternList,frmSearch.selCenterList.selectedIndex,0,false,false,valPattern,txtPattern,cntPattern)};">
	<center>
	<form method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	<p>
	<table WIDTH="310px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>" align="center">
<%	'検索結果表示件数%>
		<tr>
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP WIDTH="300px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<table BORDER="0" CELLSPACING="0" CELLPADDING="0">
				<tr>
					<td width="70%">
						<select size="1" name="selKensu" style="WIDTH:45px">
				<%		for apintIndx=5 to 25 step 5
							if apintIndx=cint(agintHyoujiKensu) then
				%>
								<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
				<%			else%>
								<option value="<%=apintIndx%>"><%=apintIndx%></option>
				<%			end if
						next%>
						</select>
						<font color="black">件</font>
					</td>
					<td width="30%">
						<input type="button" value="入力リセット" style="WIDTH: 80px" id="reset1" name="resClear" onclick="Javascript:reset();">
					</td>
				</tr>
				</table>
			</td>
		</tr>
<%	if agintKidouFlg = 3 then	'本部起動時
		'配送センター名 %>
		<tr>
			<td NOWRAP WIDTH="20%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送部門名</font>
			</td>
			<td NOWRAP WIDTH="80%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selCenterList" style="WIDTH:100%"
				 onchange="csChgSecondListValue(
				 frmSearch.selPatternList,frmSearch.selCenterList.selectedIndex,0,false,false,valPattern,txtPattern,cntPattern);">
						<%call csMakeList(agstrCenterMTbl,0,1,0,false,agintCenterCnt)%>
				</select>
<%	else%>
			<input type="hidden" name="selCenterList" value="<%=agintTenpo%>">			
		</tr>
<%	end if%>
		<tr>
			<td NOWRAP WIDTH="20%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送パターン</font>
			</td>
			<td NOWRAP WIDTH="80%" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" name="selPatternList" style="WIDTH:100%">
				<%if agintKidouFlg = 4 then	'店舗起動時
					call csMakeList(agstrPatternMTbl,1,2,0,false,agintPatternCnt)
				end if%>	
				</select>
		</tr>
		
		<tr height="26px">
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">配送設定</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoSettei" checked>設定
				<input type="radio" value="1" name="rdoSettei">未設定
				<input type="radio" value="2" name="rdoSettei">全て
			</td>
		</tr>
		
		<tr height="26px">
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">検索条件</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type="radio" value="0" name="rdoJoken" checked>配送
				<input type="radio" value="1" name="rdoJoken">締時間
			</td>
		</tr>
		<tr height="26px">
			<td NOWRAP WIDTH="60px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">店舗絞込</font>
			</td>
			<td NOWRAP WIDTH="250px" bgcolor="<% = MASTER_TABLE_FIELD %>">ｺｰﾄﾞ：
				<input type="text" name="txtFromCd" STYLE="width:50px" maxlength="4">～
				<input type="text" name="txtToCd" STYLE="width:50px" maxlength="4"><br>
				名称：＊<input type="text" name="txtName" STYLE="width:180px" maxlength="30">＊
			</td>
		</tr>

	</table>

	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidTenpo" value="<%=agintTenpo%>">
	<input type="hidden" name="hidKidouFlg" value="<%=agintKidouFlg%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidUpFlg" value="0">

	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
function afGetCenter()
'************************************************************************
'*  関数名　　: function afGetCenter() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送センターデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	afGetCenter = false
	
	'M_店舗からデータ取得
	xStr = " SELECT 店舗CD,店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 店舗区分=2"
	xStr = xStr & " ORDER BY 店舗CD"
	
	agbooCenterRes=cfMkArraySearchData(xStr,agintCenterCnt,agstrCenterMTbl,True)
	
   	select case agbooCenterRes
	case SQL_NG
	'エラー
		agintError="99"
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		call asMessageHTML(0)
%>
		<script Language="JavaScript">
		<!--
			parent.fraCommand.location.href = "command.asp?kensaku=1";
		-->
		</script>
<%
		exit function
	end select
	
	afGetCenter = true
	
End function
%>

<%
function afChkCenter()
'************************************************************************
'*  関数名　　: function afChkCenter() 
'*  版数　　　: 001
'*  機能概要　: 本部ないし配送センターかのチェック
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/12/26 Ver 001 版数を001とする  by toho大森
'************************************************************************

	afChkCenter = false
	
	'M_店舗からデータ取得：本部か配送部門
	xStr = " SELECT 店舗CD,店舗名称"
	xStr = xStr & "  FROM M_店舗"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "   AND 店舗CD=" & agintTenpo
	xStr = xStr & "   AND 店舗区分 IN(1,2)"
	xStr = xStr & " ORDER BY 店舗CD"
	
	agbooCenterRes=cfMkArraySearchData(xStr,agintCenterCnt,agstrCenterMTbl,True)
	
   	select case agbooCenterRes
	case SQL_NG
	'エラー
		agintError="99"
		call asMessageHTML(SQL_NG)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		call asMessageHTML(4)
%>
		<script Language="JavaScript">
		<!--
			parent.fraCommand.location.href = "command.asp?kensaku=1";
		-->
		</script>
<%
		exit function
	end select
	
	afChkCenter = true
	
End function
%>

<%
function afGetPattern()
'************************************************************************
'*  関数名　　: function afGetPattern() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の配送センターパターンデータ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************

	afGetPattern = false
	
	'M_配送パターンからデータ取得
	xStr = " SELECT 配送部門CD,配送ﾊﾟﾀｰﾝCD,配送ﾊﾟﾀｰﾝ名称"
	xStr = xStr & "  FROM M_配送ﾊﾟﾀｰﾝ"
	xStr = xStr & " WHERE 企業CD=" & aglngKigyoCd
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 配送部門CD=" & agintTenpo
	end if
	xStr = xStr & " UNION"
	xStr = xStr & " SELECT 店舗CD,0,'基本配送'"
	xStr = xStr & "   FROM M_店舗"
	xStr = xStr & "  WHERE 企業CD=" & aglngKigyoCd
	xStr = xStr & "    AND 店舗区分=2"
	if agintKidouFlg = 4 then
		xStr = xStr & "   AND 店舗CD=" & agintTenpo
	end if	
	xStr = xStr & " ORDER BY 配送部門CD,配送ﾊﾟﾀｰﾝCD"	

	agbooPatternRes=cfMkArraySearchData(xStr,agintPatternCnt,agstrPatternMTbl,True)
	
   	select case agbooPatternRes
	case SQL_SUCCESS	
	'正常
	case SQL_NG
	'エラー
		agintError="99"
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError="1"
		exit function
	end select
	
	afGetPattern = true
	
End function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/25 Ver 001 版数を001とする  by 元野
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<%
sub asMessageHTML(MsgCd)
'************************************************************************
'*  関数名　　: Sub asMessageHTML() 
'*  版数　　　: 001
'*  機能概要　: 処理終了HTML文作成
'*  引数　　　: MsgCd
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2005/02/24 Ver 001 版数を001とする  by 元野
'************************************************************************
	Dim apstrMsg

	select case MsgCd
		case 0
			apstrMsg = "配送センターが登録されていません"
		case 1
			apstrMsg = "配送パターンが登録されていません"
		case 2
			apstrMsg = "店舗マスタが登録されていません"
		case 3
			apstrMsg = "地区マスタが登録されていません"
		case 4
			apstrMsg = "本部または配送センター以外は利用できません"
		case 5
			apstrMsg = "更新しました"
		case SQL_NG
			apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	'HTML作成
	
	%>	
	<body>
	<center>
	<table border="0" cellspacing="0" cellpadding="0" align="center" height="100%" width="100%">
	<tr align="center"><td nowrap align="center"><font color="red"><strong><%= apstrMsg%><strong></font>
	</td></tr></table></center>
	</body>
	</html>
<%
end sub
%>

