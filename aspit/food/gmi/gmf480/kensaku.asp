<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 企業食材ﾏｽﾀの検索画面を作成
'*  備考　　　　　:
'*  更新履歴　　　: 2001/05/07 Ver 001 版数を001とする  by 中本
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

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
//	parent.fraList.location.href="../null.asp";
}


-->
</script>
</head>

<%
	Dim agstrDaibunruiMData()		'大分類Mデータ
	Dim agstrShiiresakiMData()		'仕入先Mデータ
	Dim agstrTblData()				'検索結果データ
	Dim aglngRcdNum					'レコードナンバー
	Dim aglngTotalData				'検索データ総数
	Dim agblnResultFlg				'検索結果フラグ
	
	Dim aglngKigyoCd				'引継企業コード
	dim agstrUserId					'引継ﾕｰｻﾞID
	
	Dim aglngHyojiKensu				'検索結果表示件数
	Dim aglngDaibunruiCd			'大分類コード	
	dim agstrDaibunruiNm			'大分類名称
	Dim agstrFrom					'検索FROM
	Dim agstrTo						'検索To
	Dim aglngShiiresakiCd			'仕入先コード	

	Dim aglngDaibunruiTotalData		'大分類マスタ取得件数
	Dim aglngShiiresakiTotalData	'仕入先マスタ取得件数
	
	'メイン
	call Main

	'仕入先検索画面を使用
	call csOpenSiireSubWin()

Sub Main()

	'セッションチェック
	if not cfSessionChk then exit sub

	'引継情報を変数に格納
	aglngKigyoCd = Session("wk_ComCD")
	agstrUserId = Session("LogonID")

	'大分類マスタ、仕入先マスタを検索し、データを配列に格納
	if afSelect_DaibunruiM() = false then exit sub
	if afSelect_ShiiresakiM() = false then exit sub
%>	
	<center>
	<body onload="afCommandRedraw();">
	<table>
	<form action="list.asp" method="post" name="frmSearch" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKigyoCd" value="<%=aglngKigyoCd%>">
	<input type="hidden" name="hidUserId" value="<%=agstrUserId%>">
	<tr>
	<td>
		<table WIDTH="330px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<%	'大分類 
			call asEditHTML_DaibunruiM
		'仕入先
			'call asEditHTML_ShiiresakiM
	%>
		</table>
	</td>
	</tr>
	</form>
	</table>
	</form>
	</center>
	</body>
	</html>
<%
end sub
%>

<%
Sub asEditHTML_DaibunruiM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_DaibunruiM() 
'*  版数　　　: 001
'*  機能概要　: 大分類CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 中本
'*  更新履歴　: 2010/12/25 Ver 002 全店未使用ﾌﾗｸﾞを追加  by 東嶋
'************************************************************************
	Dim aplngIdx
	Dim aplngCd		'
	
%>	
<script language="JavaScript">
<!--	
var popHelp;
function ajPop()
{
	asWindowChk();
	
	var url
	var option
	url = 'pop.asp'

	option = 'width=550,height=300,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=no'

	popHelp = window.open(url,'Help',option)

}
//ｳｲﾝﾄﾞｳを閉じる
function asWindowChk()
{
	if (popHelp==null){
		return true;	}
	if (popHelp.closed){
		return true;
	}else{
		popHelp.close();}
}

//-->
</script>
<%	
	'検索結果データ表示
%>  <tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
		</td>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select name="selKensu">
				<option value="5">5</option>
				<option value="10" selected>10</option>
				<option value="15">15</option>
				<option value="20">20</option>
				<option value="25">25</option>
			</select>件
		</td>
		<td align="left" bgColor="<% = MASTER_TABLE_FIELD %>">
			<input type="button" value="入力リセット" onclick="reset();" style="HEIGHT: 22px; WIDTH: 80px">
		</td>
	</tr>
	<tr>
		<td align="left" bgColor="<% = MASTER_TABLE_TITLE %>">
			<font color="white"><A href='javascript:ajPop();'>検索条件</a></font>
		</td>
		<td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap id="chkPlace" colspan="1">
			<input type=checkbox name=chkNowUse >企業食材</td>
		<td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap id="chkPlace" colspan="1">
			<input type=checkbox name=chkUse >使用分
			<input type=checkbox name=chkNoUse>未使用分
			<input type=checkbox name=chkUnMisiyou>全店未使用</td>
		<td align="left" bgColor="<% = MASTER_TABLE_FIELD %>" noWrap id="chkPlace" colspan="1">
		
			<input type=checkbox name=chkUnMatch>単価ｱﾝﾏｯﾁ分
		</td>
    </tr>
    <tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">仕入先名</font>
		</td>
		<td NOWRAP  HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="2">
			<select id="selShiiresakiList" name="selShiiresakiList" style="WIDTH:280px">
<%
				call csMakeList(agstrShiiresakiMData,0,1,"NOSELECT",true,aglngShiiresakiTotalData)
%>
			</select>
		</td>
<%		'仕入先検索ボタン（仕入先検索共通画面へ）%>
		<td bgColor="<% = MASTER_TABLE_FIELD %>">
			<INPUT type="button" value="仕入先検索" id=button1 name=btnSearchShiiresaki style="HEIGHT: 22px; WIDTH: 80px" onclick="csOpenSiireSubWin('frmSearch.selShiiresakiList',null)">
		</td>

	</tr>
    <tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">大分類名</font>
		</td>
		<td NOWRAP WIDTH="160px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<select id="selDaibunruiList" name="selDaibunruiList" style="WIDTH:280px">
	
<%
			call csMakeList(agstrDaibunruiMData,0,1,"NOSELECT",True,aglngDaibunruiTotalData)
%>
			</select>
		</td>
	</tr>
	<tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">コード</font>
		</td>
		<td NOWRAP WIDTH="*" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<INPUT TYPE="TEXT" NAME="txtFrom" style="width:100px; text-align:right" maxlength="13">　～　
			<INPUT TYPE="TEXT" NAME="txtTo" maxlength="13" style="width:100px; text-align:right">
		</td>
	</tr>

    <tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
			<font color="white">名称</font>
		</td>
		<td NOWRAP WIDTH="*" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			＊<INPUT TYPE="TEXT" NAME="txtName" style="width:193px; text-align:left" maxlength="25">＊
		</td>
	</tr>
<%
end sub
%>

<%
Sub asEditHTML_ShiiresakiM()
'************************************************************************
'*  関数名　　: Sub asEditHTML_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 仕入先CD表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	Dim aplngIdx	'ループカウンタ
	Dim aplngCd		'
	
	'検索結果データ表示
%>
	<tr>
		<td NOWRAP WIDTH="65px" HEIGHT="20px" bgcolor="<% = MASTER_TABLE_TITLE %>" >
		<font color="white">仕入先名</font>
		</td>
		<td NOWRAP  HEIGHT="20px" bgcolor="<% = MASTER_TABLE_FIELD %>" colspan="3">
			<select id="selShiiresakiList" name="selShiiresakiList" style="WIDTH:160px" multiple size=3>
<%
				call csMakeList(agstrShiiresakiMData,0,1,"NOSELECT",true,aglngShiiresakiTotalData)
%>
			</select>
<%			'仕入先検索ボタン（仕入先検索共通画面へ）%>
			<INPUT type="button" value="仕入先検索" id=button1 name=btnSearchShiiresaki style="HEIGHT: 22px; WIDTH: 80px" onclick="csOpenSiireSubWin('frmSearch.selShiiresakiList',null)">
		</td>
	</tr>
<%
end sub
%>

<%
Function afSelect_DaibunruiM()
'************************************************************************
'*  関数名　　: Function afSelect_DaibunruiM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の大分類名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/05/07 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_DaibunruiM = false

	'HTML作成		
    xStr = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " &  aglngKigyoCd 
    xStr = xStr & " ORDER BY 大分類CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngDaibunruiTotalData,agstrDaibunruiMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		'call asErrorHTML_DaibunruiNM(SQL_DATA_NONE)
		'exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_DaibunruiNM(SQL_NG)
		exit function
	end select

	afSelect_DaibunruiM = true

end Function
%>

<%
Function afSelect_ShiiresakiM()
'************************************************************************
'*  関数名　　: Function afSelect_ShiiresakiM() 
'*  版数　　　: 001
'*  機能概要　: 検索条件部の仕入先名データセット
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/18 Ver 001 版数を001とする  by 中本
'************************************************************************

	afSelect_ShiiresakiM = false

	'HTML作成		
	xStr = "select M_企業仕入先.仕入先CD,M_企業仕入先.仕入先略称 From M_企業仕入先"
	xStr = xStr & " where M_企業仕入先.企業CD = " & aglngKigyoCd  
	xStr = xStr & " order by M_企業仕入先.仕入先CD"

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(xStr,aglngShiiresakiTotalData,agstrShiiresakiMData,True)
		
	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML_ShiiresakiNM(SQL_DATA_NONE)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call asErrorHTML_ShiiresakiNM(SQL_NG)
		exit function
	end select

	afSelect_ShiiresakiM = true

end function
%>

<%
Sub asErrorHTML_ShiiresakiNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_ShiiresakiNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asSiireM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=仕入先関連のマスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asSiireM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

<%
Sub asErrorHTML_DaibunruiNM(apintErrorNumber)
'************************************************************************
'*  関数名　　: Sub asErrorHTML_DaibunruiNM() 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: apintErrorNumber:エラーの種類
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/01/22 Ver 001 版数を001とする  by 中本
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function asDaibunruiM_NONE_HTML(apintError)
	{
		if (apintError == <%= SQL_DATA_NONE%>) { 
			parent.location.href="data_none.asp?xMsg=大分類マスタにデータがありませんでした";
		}else{
			parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
		}
	}
	-->
	</script>
	<body onload="asDaibunruiM_NONE_HTML(<%=apintErrorNumber%>);">
	</body>
	</html>
<%	
end sub
%>

