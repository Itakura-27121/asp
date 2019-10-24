<%@ Language=VBScript %>
<% Option Explicit %>
<%
'****************************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 企業食材単価マスタの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/07 Ver 001 版数を001とする  by 東嶋
'*                : 2001/10/29 Ver 002 by Miyagi 売上日の選択可能範囲を変更
'*              　: 2007/03/14 Ver 7.3.8 入力リセット時のバグ修正 by 飯塚
'*              　: 2009/10/13 Rev 9.10.13 入力制御機能追加 by Seike
'****************************************************************************************
%>
<%
'****************************************************************************************
' INCLUDE 
'****************************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = SELL_STYLESHEET %>">

<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
	history.forward();

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.Uri_Year", _
					"document.frmSearch.Uri_Month", _
					"document.frmSearch.Uri_Day","Youbi" %>
	return true;
}

var subWin;
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (subWin==null){
		return true;
	}
	if (subWin.closed){
		return true;
	}else{
		subWin.close();
	}
}
-->
</script>
</head>

<%

	Dim aglngKigyoCd				'引継企業CD
	dim aglngTenpoCd				'店舗コード
	
	Dim aglngTotalData				'企業仕入先検索データ総数
	
	Dim agstrKesunbiData()			'決算日検索結果データ
	Dim aglngKesunbiTotalData		'決算日検索データ総数
	Dim agstrSysDate
	Dim agstrResultFlg				'検索結果フラグ
	Dim agintError					'エラー処理コード
	Dim agintIdx					'カウンタ
	Dim agstrKessanD				'決算日
	Dim agstrKessanM				'決算月
	DIm agintNendoFlg				'年度フラグ
	Dim agintGetudoFlg				'月度フラグ
	Dim agstrNendo
	Dim agstrFrom
	Dim agstrTo
	Dim agintTenpoHonbuFlg		'店舗起動or本部起動
	Dim agstrTenpoTbl()			'店舗配列
	dim aglngTenposu			'店舗数
	dim agstrComboFlg			'ﾌﾗｸﾞ
	Dim i						'カウンタ
	
	'■Rev9.10.13■
	Dim agstrBaseDate			'閉店基準日
	Dim agvalTblCnt				'テーブルカウント
	Dim agvalTblData()			'テーブルデータ
	Dim agintTenpoKbn			'店舗区分（0:店舗 1:本部 2:配送部門）
	'■by Seike■
	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	'javascript呼び出し
	Call csOpenTenpoSubWin()
		
	'ログイン情報から企業CDを変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	
	'ログイン情報から店舗CDを変数に格納
	aglngTenpoCd = Session("wk_BrcCD")
	
	'M_企業から売上日の選択範囲取得 ------2001/10/29 miyagi 追加
		if afGetHiduke() = false then
			call asErrorHTML()
			exit sub
		end if
	'M_店舗を検索し、データを配列に格納
		if afGetData() = false then 
			call asErrorHTML()
			exit sub
		end if
	'■Rev9.10.13 add■
	'上記を一回の関数で行う＆閉店対応	
	if afGetUserData() = false then 
		call asErrorHTML()
		exit sub
	end if
	'■by Seike■
%>

	<center>
	<body onload="frmSearch.Uri_Year.focus();afGetYoubi();" onunload="asWindowChk();">
	<table>
		<tr>
			<td align="center">
				<form width="90%" align="center" height="100%" action="meisai.asp?hidstart=<%=request("hidstart")%>&nextjyoken=<%=request("nextjyoken")%>" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
					<input type="hidden" name="hidKigyoCd" value="<% = aglngKigyoCd %>">
					<p>
					<tr>
						<td>
							<table width="290px" border="1" cellspacing="1" cellpadding="2" bordercolor="<% = SELL_TABLE_BORDERCOLOR %>" 
								bordercolordark="<% = SELL_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = SELL_TABLE_BORDERCOLORLIGHT %>">
			
								<!--新単価開始日表示-->
								<%
									call asSet_Uriday
								%>
								<!--本部・店舗起動時の判断追加	2001/10/29 miyagi-->
								<%if agintTenpoKbn = "1" then%>
								<!--if agintTenpoHonbuFlg = 1 then-->
									<!--仕入先名称表示-->
									<tr>
										<td width="80px" height="26px" bgcolor="<% = SELL_TABLE_TITLE %>">
											<font color="white">店舗名称</font>
										</td>
										<td nowrap width="100%" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
											<select size="1" id="tenpoList" name="seltenList" style="HEIGHT:20px; WIDTH:100%">
												<!--%call csMakeList(agstrTenpoTbl,1,3,request("hidTenpocd"),false,aglngTenposu)%-->
												<%call csMakeList(agvalTblData,1,3,request("hidTenpocd"),false,agvalTblCnt)%>
											</select>
										</td>
										<td bgcolor="<% = SELL_TABLE_FIELD %>" noWrap>
											<input type="button" value="店舗検索" style="WIDTH:100px" name="btnSrcTenpo" 
											       onclick="asWindowChk();csOpenTenpoOnlySubWinS('frmSearch.tenpoList', '<%= aglngKigyoCd%>', '<%= agstrBaseDate%>', undefined, 0);">
										</td>
									</tr>
								<%else%>
									<%'■Rev9.10.13■%>
									<input type="hidden" name="seltenList" value="<%=agvalTblData(1,0)%>">
									<!--input type="hidden" name="seltenList" value="<=agstrTenpoTbl(1,0)>"-->
									<%'■by Seike■%>
								<%end if%>
							</table>
							<input type=hidden name="Taisyo_From" value=<%=left(agstrFrom,4) & mid(agstrFrom,6,2) & right(agstrFrom,2)%>>
							<input type=hidden name="Taisyo_To"   value=<%=agstrTo%>>
							<input type="hidden" name="hidstart" value="<%=Request("hidstart")%>">
							<input type="hidden" name="nextjyoken" value="<%=request("nextjyoken")%>">
							<input type="hidden" name="hidKensakuHoukou" value="0">	<!--検索方向(0：初期表示)-->
							<input type="hidden" name="hidRcdNumber" value="0">		<!--表示先頭位置-->
							<input type="hidden" name="hidKoushinFlg" value="0">	<!--更新フラグ-->
							<input type="hidden" name="hidMode" value="0">			<!--検索モード-->
							<%'■Rev9.10.13■%>
							<input type="hidden" name="hidTenpokbn" value="<%=agintTenpoKbn%>">
							<%'■by Seike■%>
						</td>
					</tr>
				</form>
			</td>
		</tr>
	</table>
    <script language=javascript>
    <!--
		//売上入力から遷移時、値格納
		if (<%=request("hidstart")%>==1){if (<%=request("hidstr")%>==0)
		{
			frmSearch.submit();
		}}
    -->
    </script>
    </body>
    </center>
    </html>
<%
end sub
%>

<%
Sub asSet_Uriday()
'************************************************************************
'*  関数名　　    : Sub asSet_Uriday() 
'*  版数　　　    : 001
'*  機能概要　    : 新単価開始日データセット
'*  引数　　　    : 無し
'*  戻り値　　    : 無し
'*  備考　　　    : デフォルト値：システム日付
'*  更新履歴　    : 2001/05/07 Ver 001 版数を001とする  by 東嶋
'*                ：2001/10/29 Ver 002 by miyagi	曜日非表示・リセットボタンの位置変更
'*              　: 2007/03/14 Ver 7.3.8 入力リセット時のバグ修正 by 飯塚
'************************************************************************
	Dim aplngYear_First		'年始め
	Dim aplngYear_Last		'年終わり
	Dim aplngIdx			'ループカウンタ
	Dim xYear
	Dim xMonth
	Dim xDay
	Dim xSelect
	
	xYear = left(request("hidDate"),4)
	xMonth = mid(request("hidDate"),6,2)
	xDay = right(request("hidDate"),2)
	
	if isnull(xYear) or xYear = "" then
		xYear = 0
	end if
	if isnull(xMonth) or xMonth = "" then
		xMonth = 0
	end if
	if isnull(xDay) or xDay = "" then
		xDay = 0
	end if

	aplngYear_First=CINT(DATEPART("YYYY",NOW)) - cint(URIAGE_YEARRANGE)
	aplngYear_Last=CINT(DATEPART("YYYY",NOW))
%>	
	<tr>
	<tr>
	   <td nowrap width="80px" height="20px" bgcolor="<% = SELL_TABLE_TITLE %>">
			<font color="white">売上日</font>
	   </td>
	   <td nowrap width="250px" HEIGHT="20px" bgcolor="<% = SELL_TABLE_FIELD %>" colspan="2">
	   <%'年Fromセット%>
			<select size="1" id="Uri_Year" name="Uri_Year" style="HEIGHT: 20px; WIDTH: 55px"onchange="afGetYoubi();">
		<%	for aplngIdx = aplngYear_First to aplngYear_Last
				if CINT(xYear) = 0 then
					xSelect = aplngYear_Last
				else
					xSelect = CINT(xYear)
				end if
		
				  if aplngIdx <> xSelect then		'システム年%>
				  	<option value="<%=CINT(aplngIdx)%>"><%=CINT(aplngIdx)%></option>
				<%else%>
				  	<option value="<%=CINT(aplngIdx)%>" selected><%=CINT(aplngIdx)%></option>
		<%
					end if
			next
		%>
			</select>
			年
			
	   <%'月Fromセット%>
			<select size="1" id="Uri_Month" name="Uri_Month" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
				if CINT(xMonth) = 0 then
					xSelect = DatePart("m",now)
				else
					xSelect = CINT(xMonth)
				end if
				
				if aplngIdx = xSelect then	'システム月%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if	
			next
			%>
			</select>
			月
			
	   <%'日Fromセット%>
			<select size="1" id="Uri_Day" name="Uri_Day" style="HEIGHT: 20px; WIDTH: 40px" onchange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if CINT(xDay) = 0 then
					xSelect = DatePart("d",now)
				else
					xSelect = CINT(xDay)
				end if
				
				if aplngIdx = xSelect then	'システム日%>
					<option value="<%=Right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option><%
				else
					%><option value="<%=Right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>
		</td>
			<!--入力リセット表示-->
		<td COLSPAN="1"  bgcolor="<% = SELL_TABLE_FIELD %>">
			<INPUT TYPE="button" VALUE="入力リセット" id=reset1 name=reset1 style="WIDTH:100px"
			onclick="asWindowChk();reset();afGetYoubi();">
		</td>
	</tr>
	
<%
end sub
%>
	
<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/07/25 Ver 001 版数を001とする  by 宮城
'*  更新履歴　: 2009/10/13 Rev.9.10.13 閉店店舗対応	by Seike
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrNendo	
	Dim apstrbefore
	Dim apstrFrom
	Dim apstrTo
	Dim apstrGetudo
	
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	'先月
	apstrbefore = dateadd("m",-1,agstrSysDate)
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & aglngKigyoCd

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gaf140")
		agintError = SQL_NG
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 3
		exit function
	case SQL_SUCCESS
	end select

	'年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ
	agintNendoFlg = apstrData(2,0)
	agintGetudoFlg = apstrData(3,0)
	
	'月・日の累計期間を算出するときに比較する
	agstrKessanM = right("00" & clng(apstrData(0,0)),2)
	agstrKessanD = right("00" & clng(apstrData(1,0)),2)
	
	'月度を検索
	apstrGetudo=cfChangeNengetudo(format(agstrSysDate,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'先月度
	apstrbefore=cfChangeNengetudo(format(apstrbefore,"yyyy/mm/dd"),agstrKessanM,agstrKessanD,agintNendoFlg,agintGetudoFlg)
	
	'年度を検索
	agstrNendo= left(apstrGetudo,4)
	call csChangeGetudo(apstrGetudo,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,apstrFrom,agstrTo)
	
	'先月度の開始日付
	call csChangeGetudo(apstrbefore,right("00" & agstrKessanM,2),right("00" & agstrKessanD,2),agintNendoFlg,agintGetudoFlg,agstrFrom,apstrTo)
	
	afGetHiduke = true
	
End function

function afGetData()
'************************************************************************
'*  関数名　　: function afGetData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/16 Ver 001 版数を001とする  by 東嶋
'************************************************************************
Dim apstrTime			'現在時間
Dim apstrDate()
Dim apintTemp

	'--------------------------------------------------str 2001/10/29 miyagi
	'客層ﾏｽﾀに必要なデータがあるか確認
	afGetData = false
	xstr = "select 企業CD from M_客層 where 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(xStr,apintTemp,apstrDate,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		agintError = 1
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
		agintError = 99
		exit function
	end select
	'--------------------------------------------------end
	
	'本部起動か店舗起動かを確認
	xstr ="SELECT M_店舗.企業CD, M_店舗.店舗CD, M_店舗.店舗区分 ,M_店舗.店舗名称 FROM M_店舗 WHERE M_店舗.企業CD = " & aglngKigyoCd & " AND M_店舗.店舗CD = " & aglngTenpoCd

	agintTenpoHonbuFlg = 0		'店舗
	select case cfMkArraySearchData(xStr,aglngTenposu,agstrTenpoTbl,True)
	case SQL_DATA_NONE
	'表示データ存在なし
		agintError = 2
		exit function
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
		agintError = 99
		exit function
	end select
	
	'if cstr(agstrTenpoTbl(2,0)) = "1" then
	'本部起動
		
		'M_店舗からデータ取得
		xstr ="SELECT 企業CD,店舗CD,店舗区分 ,店舗名称 FROM M_店舗 WHERE 店舗区分 = 0 AND 企業CD = " & aglngKigyoCd
		
		if cstr(agstrTenpoTbl(2,0)) <> "1" then
			xstr = xstr & " AND M_店舗.店舗CD = " & Session("wk_BrcCD")
			agintTenpoHonbuFlg = 0		'店舗
		else
			agintTenpoHonbuFlg = 1		'本部
		end if
		erase agstrTenpoTbl
		agstrComboFlg = cfMkArraySearchData(xStr,aglngTenposu,agstrTenpoTbl,True)
		select case agstrComboFlg
		case SQL_DATA_NONE
		'表示データ存在なし
			agintError = 2
			exit function
		case SQL_NG
		'エラー
			call csOutputLogTxt(err.number, "asGetData(list.asp):" & err.Description & "【SQL】" & xStr, "Error","gaf140")
			agintError = 99
			exit function
		end select
	'end if
	
			
	afGetData = true
End function

function afGetUserData()
'************************************************************************
'*  関数名　　: function afGetUserData() 
'*  版数　　　: 001
'*  機能概要　: 表示データを取得
'*  引数　　　: 無し
'*  戻り値　　: True 成功, False 失敗
'*  備考　　　:
'*  更新履歴　: 2001/02/16 Ver 001 版数を001とする  by 東嶋
'************************************************************************
	afGetUserData = false
	
Dim apstrSql	'SQL文
Dim apintidx
'Rev9.7.16 add
Dim xTempDay
Dim xTempData()
Dim xTemp
Dim xTempGatsudo


	'ログイン店舗の店舗区分取得（0:店舗 1:本部 2:配送部門）
	apstrSql = "SELECT 店舗区分 FROM M_店舗" 
	apstrSql = apstrSql & " WHERE 店舗CD = " & aglngTenpoCd 
	apstrSql = apstrSql & " and 企業CD = " & aglngKigyoCd 
 
	Select Case cfGetSearchData(apstrSql,agintTenpoKbn,true)
	case SQL_NG
	'ｴﾗｰ
		agintError = SQL_NG
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 2
		exit function
	case SQL_SUCCESS
	end select
	
	'ｼｽﾃﾑ日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	apstrSql = " SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD=" & aglngKigyoCd
	select case cfMkArraySearchData(apstrSql,xTemp,xTempData,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		agintError = SQL_NG
		exit function
	end select
	
	call csGetGetudo(agstrSysDate,xTempData(0,0),xTempData(1,0),xTempGatsudo)	'月度取得
	call csGetGetudoDate(xTempGatsudo,xTempData(0,0),xTempData(1,0),agstrBaseDate,xTempDay) '月度開始日取得

	'Rev9.7.16 add
	'店舗M検索
	apstrSql = "SELECT M_店舗.企業CD,M_店舗.店舗CD,店舗区分 ,店舗名称 FROM M_店舗"
	apstrSql = apstrSql & " LEFT JOIN M_店舗詳細 ON M_店舗.企業CD = M_店舗詳細.企業CD AND M_店舗.店舗CD = M_店舗詳細.店舗CD"
	apstrSql = apstrSql & " LEFT JOIN M_企業修正 ON M_店舗.企業CD = M_企業修正.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSql = apstrSql & " AND (CASE WHEN M_店舗詳細.aspitデータ終了日付<>'9999/99/99' "
	apstrSql = apstrSql & " THEN CONVERT(VARCHAR,DATEADD(Month,M_企業修正.終了店舗表示期間,M_店舗詳細.aspitデータ終了日付),111) "
	apstrSql = apstrSql & " ELSE '9999/99/99' END)>='" & agstrBaseDate & "'"
	apstrSql = apstrSql & " AND 店舗区分 = 0"	'店舗区分が「店舗」のみ抽出
	'自店舗の店舗区分が「店舗」の場合のみ自店舗のみ表示
	if agintTenpoKbn = "0" then
		apstrSql = apstrSql & " AND M_店舗.店舗CD=" & aglngTenpoCd
	end if
	apstrSql = apstrSql & " ORDER BY M_店舗.企業CD,M_店舗.店舗CD"
	
	select case cfMkArraySearchData(apstrSql,agvalTblCnt,agvalTblData,True)
	case SQL_NG
	'エラー
		'DBエラー時処理
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error","gfr110")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select

	afGetUserData = true
End function

%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成	
%>
	<script language="JavaScript">
	<!--
	function afDATA_NONE_HTML()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body onload="afDATA_NONE_HTML();">
	</body>
	</html>
<%	
end sub
%>