<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　   : kensaku.asp
'*  版数　　　　　 : 001
'*  機能概要　　　 : 検索画面を表示
'*  備考　　　　　 :
'*  更新履歴　　　 : 2006/01/26 Rev 6.1.28 新規作成 by Abe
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
<link rel="StyleSheet" type="text/css" href="<% = REFER_STYLESHEET %>">

<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();


//対象日チェック
function afTaishobiChk()
{
	//日付の妥当性チェック
	<% csChkDate "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day" %>
	return true;
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmKensaku.Taisho_Year","document.frmKensaku.Taisho_Month","document.frmKensaku.Taisho_Day","Youbi" %>
	return true;
}


var Win;
//出力用aspをオープンする
function asOpenRpt(){	
	//RptWinは第3ｳｲﾝﾄﾞｳの名前
	Win = window.open("","RptFrame","toolbar=no,menubar=no,scrollbars=no,status=no,location=no,resizable=yes");
	frmKensaku.submit();	
}

-->
</script>


</head>

<%
'変数宣言
Dim aglngGyoshaCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード
Dim agstrKigyoDataTbl()					'業態名保存配列
Dim agintKigyoDataCnt					'業態名保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agintError							'エラー処理コード
Dim i									'カウンタ
Dim agstrSysDate						'システム日付
Dim agblnResultFlg						'検索結果フラグ
Dim agintGyoshaEigyoCd					'営業所CD


	call asMain()
	call csOpenTenpoSubWin()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: sub asMain()
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngGyoshaCd = Session("wk_ComCD")
'	aglngTenpoCd = Session("wk_BrcCD")
	agintGyoshaEigyoCd = Session("wk_BrcCD")


	'検索条件の業態データ取得
	if not (afGetKigyo()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	cgstrSecondValueNm	= "valTenpo"									'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtTenpo"									'店舗リストボックスTEXT  JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"									'店舗リスト企業毎カウントJAVA格納配列名
	call csMoveArray(agstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(店舗)
	call csMakeSecondArray(agblnResultFlg,agintKigyoDataCnt,0,0,1,2)	'Java配列セット
	call csResetSel
	
	call csChgSecondListValue()


	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
dim apstrSql	'SQL文


	afGetKigyo = false
	
	'企業マスタからデータ取得
	apstrSql =	" SELECT " & _
				" M_企業仕入先.企業CD,M_企業.企業略称 " & _ 
				" FROM M_企業,M_企業仕入先 " & _
				" WHERE M_企業.企業CD = M_企業仕入先.企業CD" & _
				" AND M_企業仕入先.仕入先CD=" & aglngGyoshaCd & _
				" ORDER BY M_企業.企業CD"

'--------------------------e
	select case cfMkArraySearchData(apstrSql,agintKigyoDataCnt,agstrKigyoDataTbl,True)
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

	end select
	
	afGetKigyo = true
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
dim apstrSql	'SQL文


	afGetTenpo = false
	
	'相手先店舗取得
	apstrSql = "SELECT M_店舗.企業CD,  M_店舗.店舗CD, M_店舗.店舗名称 " & _ 
			   "FROM M_店舗 " & _
	           "ORDER BY M_店舗.企業CD, M_店舗.店舗CD"

	agblnResultFlg = cfMkArraySearchData(apstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	select case agblnResultFlg
	case SQL_NG
	'エラー
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
	
End function
%>


<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2006/01/26 Rev 6.1.28 新規作成 by Abe
'************************************************************************
Dim aplngYear_First		'年始め
Dim aplngYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintDate
Dim apintYear
Dim apintMonth


	'年始め、終わりセット
	aplngYear_First = DatePart("yyyy",dateadd("yyyy",-1,now))
	aplngYear_Last = DatePart("yyyy",dateadd("yyyy",1,now))
	
	apintYear=DatePart("yyyy",now)			'当年
	apintMonth=DatePart("m",now)			'当月
	apintDate=cint(right(agstrSysDate,2))	'月末日


%>
	<!--HTML本文開始-->
	<body onload="frmKensaku.Taisho_Year.focus();afGetYoubi();
				csChgSecondListValue(frmKensaku.selTenpo,
				frmKensaku.selKigyo.selectedIndex,
				null,
				true,
				true,
				valTenpo,
				txtTenpo,
				cntTenpo);">
	<form action method="POST" name="frmKensaku">
	
	<!--検索条件ヘッダ-->
	<table height="100%" width="100%" align="center">
	<tr><td>

	<!--検索条件-->
	<table WIDTH="300px" BORDER="1" CELLSPACING="1" CELLPADDING="0" align="center" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		
		<td WIDTH="60px" bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">納品日</font>
		</td>
		<td noWrap HEIGHT="20px" bgcolor="<% = REFER_TABLE_FIELD %>">
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange="afGetYoubi();">
			<%
			for aplngIdx = aplngYear_First to  aplngYear_Last
				if aplngIdx = apintYear then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			
			<!--月-->
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月
			
			<!--日-->
			<select size="1" name="Taisho_Day" style="HEIGHT: 20px; WIDTH: 40px" onChange="afGetYoubi();">
			<%
			for aplngIdx = 1 to  31
				if aplngIdx = apintDate then	%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			日
			<font id="Youbi"></font>
		</td>
	</tr>
	<tr>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">企業名</font>
		</td>
		<!--企業データ-->
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>

			<select name="selKigyo" style="WIDTH: 240px" onchange="csChgSecondListValue(frmKensaku.selTenpo,
																	frmKensaku.selKigyo.selectedIndex,
																	null,
																	true,
																	true,
																	valTenpo,
																	txtTenpo,
																	cntTenpo);">
				<option selected value="0">選択なし</option>
			<%
					for i=0 to agintKigyoDataCnt-1
			%>
						<option value="<% = agstrKigyoDataTbl(0,i) %>"><% = agstrKigyoDataTbl(1,i) %></option>
			<%
					next
			%>
			</select>

		</td>
	</tr>
	<tr>
		<td bgcolor="<% = REFER_TABLE_TITLE %>" width="60px" nowrap>
			<font color="white">店舗名</font>
		</td>
		<!--店舗データ-->
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			<select multiple size="4" name="selTenpo" style="WIDTH: 240px">
			</select>
		</td>
	</tr>
	</table>	
	
	
	</td>
	</tr>
	
	</table>	
	
	<input type="hidden" name="hidHakkoKbn" value="0">

	<input type="hidden" name="hidGyoshaCd" value="<% = aglngGyoshaCd %>">
	<input type="hidden" name="hidGyoshaEigyoCd" value="<% = agintGyoshaEigyoCd %>">
	<input type="hidden" name="hidUserId" value="<% = Session("LogonID") %>">
	<input type="hidden" name="hidSessionId" value="<% = session.SessionID %>">

	</form>
	</body>

	</html>
<%
End Sub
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
'*  更新履歴　: 2006/01/26 Rev 6.1.28 新規作成 by Abe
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
