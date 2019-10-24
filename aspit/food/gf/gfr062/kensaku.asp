<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示（FCジー機能）
'*  備考　　　　　:
'*  更新履歴      : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'*  　　　　　　　: 2011/04/26 Rev 11.4.26 金額赤字表示機能追加 by 神田
'*  　　　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			'所属企業コード
    Dim aglngTenpoCd			'所属店舗コード
    Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】

    Dim agstrTenpoDataTbl()		'店舗名保存配列
    Dim agintTenpoDataCnt		'店舗名保存配列・件数
    Dim agstrKigyoDataTbl()
    Dim agintKigyoDataCnt
    Dim apstrTenpoResult
    Dim apstrKigyoResult

    Dim apstrGatsudo
    Dim agstrSysDate
    Dim apBaseDate

	call asMain()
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
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		'企業CD
	aglngTenpoCd = Session("wk_BrcCD")		'店舗CD

	'企業マスタの情報取得
	if afGetKigyo() = false then exit sub

	'店舗マスタの情報取得
    if afGetTenpo() = false then exit sub

	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀﾁｪｯｸ
	if afGetZaikoM() = false then exit sub

	'HTML作成
	call asMakeHTML
	
End Sub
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
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'*  　　　　　: Rev 17.6.20   No.17_033  在庫履歴ファイルのデータ削除対応 検索条件部対象月範囲変更  by tamura
'************************************************************************
Dim xIdx

	call csMoveArray(agstrKigyoDataTbl,cgintFirst)					'配列セット(企業)	
	call csChgSecondListValue	
	
	' 企業 - 店舗セレクトボックスの関連を作成
	cgstrSecondValueNm	= "valTenpo"								'店舗リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"									'店舗リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"								'店舗リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)					'配列セット(店舗)
	call csMakeSecondArray(apstrTenpoResult,agintKigyoDataCnt,2,3,1,2)	'Java配列セット
	

%>
	<!--HTML本文開始-->
	<body onload="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);" onunload="afjWinClose();">
	<form action="crw.asp" method="post" name="frmKensaku" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<table width="480px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
		<!--対象日-->
	    <tr>
		    <td nowrap width="80px" bgcolor="<% = GF_TABLE_TITLE %>">
		    	<font color="white">対象月</font>
		    </td>
			<td noWrap HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
				<!--年-->
				<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
				<%
				for xIdx = DatePart("yyyy",dateadd("yyyy",-2,agstrSysDate)) to left(agstrSysDate,4)
					if (xIdx = year(apstrGatsudo)) then	%>
						<option value="<%=xIdx%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=xIdx%>"><%=xIdx%></option><%
					end if			
				next 
				%>
				</select>
				年
				
				<!--月-->
				<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
				<%
				for xIdx = 1 to  12
		
					if (xIdx = month(apstrGatsudo)) then	'システム月度か？%>
						<option value="<%=right("00" & xIdx,2)%>" selected><%=xIdx%></option>
					<%else%>
						<option value="<%=right("00" & xIdx,2)%>"><%=xIdx%></option><%
					end if
				next 
				%>
				</select>
				月度
				
			</td>
        </tr>
	    <!--企業データ-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GF_TABLE_TITLE %>">
				<font color="white">企業名(E)</font>
			</td> 
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
				<select name="selKigyo" style="WIDTH:100%" size="1" onchange="csChgSecondListValue(frmKensaku.selTenpo,frmKensaku.selKigyo.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);
						   afjWinClose();">
					<% call csMakeList(agstrKigyoDataTbl,0,1,null,false,agintKigyoDataCnt) %>
				</select>
			</td>
		</tr>
	    <!--店舗データ-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GF_TABLE_TITLE_SEARCH %>">
				<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0; cursor:pointer;"
				 onclick="asOpenTenpoSubWinS_multiChk()">
				<tr>
					<td align="left">
						<font color="white">店舗名</font>
					</td align="right">
					<td align="right">
						<img src="../images/megane.png" width="23px" height="23px">
					</td>
					<td width="5px"></td>
				</tr>
				</table>
			</td> 
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" width="400px">
				<select name="selTenpo" style="WIDTH:100%" multiple size="4">
				</select>
			</td>
		</tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
    <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidBaseDate"	value="<% =apBaseDate%>"> 
    
    </td>
    </tr>
    </table>
	</form>
	</body>
	</html>
<%
	call csOpenTenpoSubWinS_multiChk
	
End Sub
%>

<%
function afGetKigyo()
'************************************************************************
'*  関数名　　: function afGetKigyo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の企業ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim xSql		'SQL文
Dim aplngTenpoCd	'店舗ｺｰﾄﾞ
Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
Dim xTemp
Dim xCnt
Dim xTempArray()

	afGetKigyo = false
		
	xSql = "Select 決算日,月度ﾌﾗｸﾞ From M_企業 Where M_企業.企業CD=" & aglngKigyoCd & "" 

	Select Case cfMkArraySearchData(xSql,xCnt,xTempArray,true)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asErrorHTML(0)
		exit function
	end select
		
	'基点日（ｼｽﾃﾑ日付の開始日）を取得	
	agstrSysDate=left(cfSetDatetime(),10)
	call csGetGetudo(agstrSysDate,cint(xTempArray(0,0)),cint(xTempArray(1,0)),apstrGatsudo)	
	call csGetGetudoDate(apstrGatsudo,cint(xTempArray(0,0)),cint(xTempArray(1,0)),apBaseDate,xTemp)	'対象日取得	
	
	'SQL文作成
	
	'検索データの取得
	apstrKigyoResult = cfGetKigyoE(aglngKigyoCd, apBaseDate, 0, agintKigyoDataCnt, agstrKigyoDataTbl, True)
	Select Case apstrKigyoResult
		case SQL_DATA_NONE,SQL_DATA_DEL
			'データ無し処理
			call asErrorHTML(0)
			exit function
		case SQL_NG
			'Dbエラー時処理
			call csOutputLogTxt(err.number, "afGetKigyo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			call asErrorHTML(99)
			exit function
	end select

	afGetKigyo = true

End function
%>

<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
    Dim xSql				'SQL文
    Dim xTemp
    Dim xCnt
    Dim xTempArray()

	afGetTenpo = false
	
	apstrTenpoResult = cfGetTenpoE(aglngKigyoCd, apBaseDate, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
	select case apstrTenpoResult
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
	
End function
%>

<%
function afGetZaikoM()
'************************************************************************
'*  関数名　　: function afGetZaikoM() 
'*  版数　　　: 001
'*  機能概要　: 在庫ｺﾝﾄﾛｰﾙﾏｽﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
Dim apstrSql	'SQL文
Dim apintCD

	afGetZaikoM = false
	
	'在庫ｺﾝﾄﾛｰﾙﾏｽﾀの存在ﾁｪｯｸ
	apstrSql = "SELECT M_在庫ｺﾝﾄﾛｰﾙ.企業CD " 
	apstrSql = apstrSql & " FROM M_在庫ｺﾝﾄﾛｰﾙ " 
	apstrSql = apstrSql & " left join M_店舗"
	apstrSql = apstrSql & "   ON M_在庫ｺﾝﾄﾛｰﾙ.企業CD=M_店舗.企業CD"
	apstrSql = apstrSql & " WHERE M_店舗.企業CD=" & aglngKigyoCd
	apstrSql = apstrSql & "    OR M_店舗.FCｻﾞｰ企業CD=" & aglngKigyoCd
	
	select case cfGetSearchData(apstrSql,apintCD,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		call csOutputLogTxt(err.number, "afGetZaikoM(kensaku.asp):" & err.Description & "【SQL】" & apstrSql, "Error",SESSION("PROCID"))
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetZaikoM = true
	
End function
%>

<%
Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴  : 2010/04/13 Rev 10.4.13 新規作成（SVF化対応、FCE･FCR･SVR対応）　by 大庭
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../gfr060/error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--

//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var xDate;
	//システム月以後はエラー
	xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value;
	if ('<%=apstrGatsudo%>'<xDate){
		alert("未来日付は指定できません");
		return false;
	}
	
	if (frmKensaku.selTenpo.value==''){
		alert("店舗を選択してください");
		return false;			
	}		
		
	return true;
}



//店舗検索サブウィンドウ
function asOpenTenpoSubWinS_multiChk(){

	var jKigyoCd
	if (frmKensaku.selKigyo.value==0){
		jKigyoCd=''
	}else{
		jKigyoCd=frmKensaku.selKigyo.value
	}

	csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apBaseDate%>',0,2,jKigyoCd,undefined,12)
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}	

-->
</script>