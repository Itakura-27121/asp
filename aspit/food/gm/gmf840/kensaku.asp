<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : kensaku.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
//表示件数セット
function asSetDispCnt(chkNo)
{
	csSetCookie("DefaultKensu",chkNo);
}

function asSetKensu(){
	var jchkNo
	jchkNo = csGetCookie("DefaultKensu");
	if (jchkNo==""){jchkNo=10}
	frmKensaku.selKensu.value=jchkNo;	
}
-->
</script>

</head>

<%
call csGetCookie
call csSetCookie

'変数宣言
Dim aglngKigyoCd						'所属企業コード
Dim aglngTenpoCd						'所属店舗コード

Dim agstrDaibunruiDataTbl()				'大分類名保存配列
Dim agintDaibunruiDataCnt				'大分類名保存配列・件数
Dim agstrTenpoDataTbl()					'店舗保存配列
Dim agintTenpoDataCnt					'店舗保存配列・件数
Dim agstrCyubunruiDataTbl()				'中分類名保存配列
Dim agintCyubunruiDataCnt				'中分類名保存配列・件数
Dim agintError							'エラー処理コード
Dim agstrSql
Dim agintTenpoKbn						'店舗区分
Dim agblnResultFlg_Cyu					'中分類検索結果フラグ
Dim agblnResultFlg_Dai					'大分類検索結果フラグ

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
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub
	
	aglngKigyoCd = Session("wk_ComCD")
	aglngTenpoCd = Session("wk_BrcCD")
			
	'店舗マスタより店舗区分取得
	if Not (afGetTenpoKbn()) then
		call asErrorHTML
		exit sub
	end if
	
	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if
			
	'検索条件の大分類データ取得
	if Not (afGetDaibunrui()) then
		call asErrorHTML
		exit sub
	end if

	'検索条件の中分類データ取得
	if Not (afGetCyubunrui()) then
		call asErrorHTML
		exit sub
	end if
						
	'-----第１階層
	call csMoveArray(agstrDaibunruiDataTbl,cgintFirst)					'大分類配列セット
	'-------------第２階層
	cgstrSecondValueNm	= "valMeisyo"									'中分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm	= "txtMeisyo"									'中分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntMeisyo"									'中分類リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(agstrCyubunruiDataTbl,cgintSecond)					'配列セット(中分類)
	call csMakeSecondArray(agblnResultFlg_Cyu,agintDaibunruiDataCnt,0,0,1,2)	'Java配列セット
	call csResetSel
									
	'関数呼出
	call csChgSecondListValue()
						
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 引継ぎ情報の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	agstrSql = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " " _
			 & "AND	  M_店舗.店舗CD = " & aglngTenpoCd & ""
			 
	select case cfGetSearchData(agstrSql,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpoKbn(kensaku.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 4
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function
%>
<%
function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apstrSql

	afGetTenpo= false

	agstrSql = "SELECT M_店舗.店舗CD,M_店舗.店舗名称 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & aglngKigyoCd & " order by 店舗CD"

	select case cfMkArraySearchData(agstrSql,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_NG	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	case SQL_DATA_NONE	'検索データ無し
		agintError = 4
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo= true
	
End function
%>

<%
function afGetDaibunrui()
'************************************************************************
'*  関数名　　: function afGetDaibunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	afGetDaibunrui = false
	
	agstrSql = "SELECT 大分類CD,大分類名称 FROM M_大分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD"
	
	agblnResultFlg_Dai = cfMkArraySearchData(agstrSql,agintDaibunruiDataCnt,agstrDaibunruiDataTbl,True)
	select case agblnResultFlg_Dai
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetDaibunrui(kensaku.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		agintError = 2
		exit function
	case SQL_SUCCESS
		
	end select

	afGetDaibunrui = true
End function
%>
<%
function afGetCyubunrui()
'************************************************************************
'*  関数名　　: function afGetCyubunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
'************************************************************************

	afGetCyubunrui = false
	
	agstrSql = "SELECT 大分類CD,中分類CD,中分類名称 FROM M_中分類 WHERE 企業CD = " & aglngKigyoCd & " ORDER BY 大分類CD,中分類CD"
	
	agblnResultFlg_Cyu = cfMkArraySearchData(agstrSql,agintCyubunruiDataCnt,agstrCyubunruiDataTbl,True)
	select case agblnResultFlg_Cyu
	case SQL_NG
	'エラー
		agintError = 99
		call csOutputLogTxt(err.number, "afGetCyubunrui(kensaku.asp):" & err.Description & "【SQL】" & agstrSQL, "Error","gmf840")
		exit function
	case SQL_DATA_NONE
	'検索データ無しエラー
		'agintError = 3
		'exit function
	case SQL_SUCCESS
		
	end select

	afGetCyubunrui = true
End function
%>
<%

sub asMakeHTML
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/06 Ver 001    版数を001とする  by 宮城
'*  更新履歴　: 2007/07/03 Ver 7.3.3  レイアウト修正   by 大庭
'************************************************************************
Dim apintidx
%>
	<!--HTML本文開始-->
	<BODY onload="frmKensaku.selDaibunrui.onchange();asSetKensu();">
	<CENTER>
	<FORM action="meisai.asp" method="post" name="frmKensaku" target="fraMeisai">
	<table BORDER=0><tr height="5px"><td></td></tr></table>
	<table WIDTH="390px" height=20px ALIGN="left" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = MASTER_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = MASTER_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = MASTER_TABLE_BORDERCOLORLIGHT %>>
	<TR>
	<TD bgcolor="<% = MASTER_TABLE_TITLE %>" ALIGN="left">
		<FONT color=white>表示件数</FONT>
	</TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" width="290px" height=20px ALIGN="left">
		<select name="selKensu" style="WIDTH:45px">
			<option value=5>5</option>
			<option value=10 selected>10</option>
			<option value=15>15</option>
			<option value=20>20</option>
			<option value=25>25</option>
		</select>
		件
	</td>
	</tr>
	<TR>
	<TD bgcolor=<% = MASTER_TABLE_TITLE %> ALIGN="left">
		<FONT color=white>店舗検索</FONT>
	</TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" width="290px" height=20px ALIGN="left">
		<select name="selTenpoList"  style="width:290px;height:20px">
		<%call csMakeList(agstrTenpoDataTbl,0,1,0,false,agintTenpoDataCnt)%>
		</select>
	</TD>
	</tr>
	<tr>
	<td bgcolor=<% = MASTER_TABLE_TITLE %> align="left">
		<FONT color=white>食材大分類</FONT></TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" width="290px" height=20px ALIGN="left" >
		<select name="selDaibunrui"  style="width:290px;height:20px" onchange="
							csChgSecondListValue(frmKensaku.selCyubunrui,
												frmKensaku.selDaibunrui.selectedIndex,
												null,true,true,
												valMeisyo,
												txtMeisyo,
												cntMeisyo);">
			<%call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",TRUE,agintDaibunruiDataCnt)%>
		</select>
	</tr>
	<tr>
	<td bgcolor=<% = MASTER_TABLE_TITLE %> align="left" width="90px" height=20px>
		<FONT color=white>食材中分類</FONT>
	</TD>
	<TD bgcolor="<% = MASTER_TABLE_FIELD %>" width="290px" height=20px ALIGN="left" >
		<select name="selCyubunrui" style="width:290px;height:20px">
		</select>
	</TD>
	</TR>
	</TABLE>	
	<INPUT type="hidden" name="hidPhase" value=0>
	<INPUT type="hidden" name="hidKensakuHoukou" value=0>
	<INPUT type="hidden" name="hidRcdNumber" value=0>
	<INPUT type="hidden" name="hidFirstFlg" value="0">
	<INPUT type="hidden" name="hidUpFlg" value=0>
	<INPUT type="hidden" name="hidCmdflg" value=0>  
	</form>
	
<%
end sub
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
'*  更新履歴　: 2002/03/06 Ver 001 版数を001とする  by 宮城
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