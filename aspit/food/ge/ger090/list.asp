<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　	 : 2001/12/19 Ver 001 版数を001とする  by にしむら
'*                : 2007/02/22 Ver 7.2.22 ボタンdisabled制御追加  by 飯塚
'*                : 2010/03/23 Rev 10.4.6 FCｼﾞｰ/ｻﾞｰ/SVR機能対応、閉店店舗対応、SVF対応	by tamura
'*  　　　　      : Rev 22.1.5 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 川上
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% =  GE_STYLESHEET %>">
<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();
	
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

//検索
function afSearch()
{
    if (parent.fraCommand.afIsEnabled(parent.fraCommand.document.imgKensaku)) {
        //プレビューボタンdisabled
        parent.fraCommand.asDisablePreviewButton();

        var xDate
        frmSearch.action="keisai.asp";
        frmSearch.submit();
        frmSearch.action="javascript:void(0);";
    }
}

//店舗検索ボタン押下時処理
function asOnClickSearchTenpo(vKigyoCd, vKitenbi)
{
	asWindowChk();
	<% if Session("PROCID") = "GER091" or Session("PROCID") = "GER092" then %>
	var jKigyouCd = frmSearch.selKigyo.options[frmSearch.selKigyo.selectedIndex].value

	if (jKigyouCd == 0) {
		jKigyouCd = ''
	}
	<% else	%>
		jKigyouCd = ''
	<% end if	%>

	csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo', vKigyoCd, vKitenbi, '', <%=Right(Session("PROCID"),1)%>, jKigyouCd, undefined, 12)
}

function asOnChangeSelKigyo()
{
	// ウィンドウを閉じる
	asWindowChk();

	// 店舗セレクトボックスを『選択無し』のみ選択状態にする
	var i
	for (i = 0; i < frmSearch.selTenpo.length - 1; i++) {
		if (frmSearch.selTenpo.options[i].value == "NOSELECT") {
			frmSearch.selTenpo.options[i].selected = true;
		} else {
			frmSearch.selTenpo.options[i].selected = false;
		}
	}
}
//-->
</script>

</head>

<%
	Dim aplngKigyoCd	'企業CD
	Dim aplngTenpoCd	'店舗CD
	dim apstrSysDate    'システム日付
	dim apintYear		'システム年
	dim apintMonth		'システム月
	Dim apstrSvrUserId	'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)
	Dim apstrKigyoData()'企業検索結果データ
	Dim aplngKigyoCnt	'企業検索データ総数
	Dim apstrKigyoResult'検索結果フラグ
	Dim apintTenpoCnt   '店舗数
	Dim apstrTenpoData()'店舗M
	Dim apstrTenpoResult'店舗検索結果
	Dim agintKbn        '店舗区分
	Dim agstrKitenbi	'基点日
	
	call csOpenTenpoSubWinS_multiChk()
	
	call Main()
	

sub Main()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'システム日付取得(yyyy/mm/dd)
	apstrSysDate=left(cfSetDatetime(),10)

	aplngKigyoCd = Session("wk_ComCD")		'企業CD
	aplngTenpoCd = Session("wk_BrcCD")		'店舗CD
	apstrSvrUserId = Session("LogonId")		'SVRﾕｰｻﾞID(ﾛｸﾞｵﾝﾕｰｻﾞID)

	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'店舗区分を取得
	if Session("PROCID") = "GER090" then		
		If (afGetTenpoKbn = False) Then
			call cfCloseDatabase
			Exit Sub
		End If
	else
		agintKbn =1
	end if
	
	'検索条件の日付ﾃﾞｰﾀ取得
	if (afGetHiduke=false) then
		call cfCloseDatabase
		exit sub
	end if
	
	'FC企業ﾏｽﾀの取得
	if Session("PROCID") <> "GER090" then			
		if Not(afGetKigyoM) then
			call cfCloseDatabase
			exit sub
		end if
	end if
	
	'M_店舗を検索し、データを配列に格納
	if Not(afGetTenpoM) then
		call cfCloseDatabase
		exit sub
	end if
	
	'DBクローズ
	call cfCloseDatabase
	
	call asEdithtml()
	
end sub
%>
<%
Function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: Function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Rev 10.4.6 新規作成 by tamura
'************************************************************************
	Dim xSql		'SQL文

	afGetTenpoKbn = False

	'店舗ｺｰﾄﾞが本部か店舗か判断	
	xSql = "SELECT 店舗区分 FROM M_店舗" & _
			   " WHERE 店舗CD=" & aplngTenpoCd & " and 企業CD = " & aplngKigyoCd 
 
	Select Case cfGetSearchData(xSql,agintKbn,false)
		Case SQL_NG
			'ｴﾗｰ
			Call csOutputLogTxt(err.number,"afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & xSql, "Error", Session("PROCID"))
			call asDisplayMsg(99)
			exit function
		Case SQL_DATA_NONE
			'検索ﾃﾞｰﾀ無し
			call asDisplayMsg(2)
			exit function
		Case SQL_SUCCESS
	End Select

	afGetTenpoKbn = True

End Function
%>
<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 基点日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/04/06 Rev 10.4.6 新規作成 by tamura
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim xTo
	Dim agstrKessanD			'決算日
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	Dim agstrGetudo
	
	Select Case cfGetKijunbi(aplngKigyoCd,agstrKitenbi,false)
	case SQL_NG
	'ｴﾗｰ
		call csOutputLogTxt(err.number, "afGetHiduke(list.asp):" & err.Description & "【SQL】" & apstrSql, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		call asDisplayMsg(1)
		exit function
	case SQL_SUCCESS
	end select

	afGetHiduke = true

End function
%>
<%
function afGetKigyoM()
'************************************************************************
'*  関数名　　	: afGetKigyoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の企業データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/04/06 Rev 10.4.6 新規作成 by tamura
'************************************************************************
	Dim xSql 
	Dim aplngIndex
			
	afGetKigyoM = false	'戻値初期化
	
	'企業配列取得
	select case Session("PROCID")
		case "GER091"
			apstrKigyoResult = cfGetKigyoR(aplngKigyoCd, agstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, false)
		case "GER092"
			apstrKigyoResult = cfGetKigyoE(aplngKigyoCd, agstrKitenbi, 0, aplngKigyoCnt, apstrKigyoData, false)
			
	end select

	select case apstrKigyoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyoM(list.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
		agintError = SQL_NG
		call asDisplayMsg(99)
		exit function
	case SQL_SUCCESS
	end select
		
	afGetKigyoM = true	'戻値セット
	
end function
%>
<%
function afGetTenpoM()
'************************************************************************
'*  関数名　　	: afGetTenpoM() 
'*  版数　　　	: 001
'*  機能概要　	: 検索条件の店舗データ取得
'*  引数　　　	: 無し
'*  戻り値　　	: True : 成功  False : 失敗
'*  備考　　　	: 
'*  更新履歴　  : 2010/04/06 Rev 10.4.6 新規作成 by tamura
'************************************************************************
	Dim xSql	
	Dim aplngIndex		'ﾙｰﾌﾟｶｳﾝﾀ
	
	afGetTenpoM = false		'戻り値初期化
	
	'検索データの取得
	select case Session("PROCID")
		case "GER090"
			apstrTenpoResult = cfGetTenpo(aplngKigyoCd, agstrKitenbi, "", apintTenpoCnt, apstrTenpoData, false)
		case "GER091"
			 apstrTenpoResult = cfGetTenpoR(aplngKigyoCd, agstrKitenbi, "", apintTenpoCnt, apstrTenpoData, false)
		case "GER092"
			apstrTenpoResult = cfGetTenpoE(aplngKigyoCd, agstrKitenbi, "", apintTenpoCnt, apstrTenpoData, false)
		case "GER093"
			apstrTenpoResult = cfGetTenpoSVR(aplngKigyoCd, apstrSvrUserId, agstrKitenbi, "", apintTenpoCnt, apstrTenpoData, false)
	end select
	
	select case apstrTenpoResult
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(2)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetTenpoM(kensaku.asp):" & err.Description, "Error",Session("PROCID"))
		call asDisplayMsg(99)
		exit function
	end select

	
	afGetTenpoM = true		'戻り値セット
	
end function
%>
<%
Sub asEdithtml()
'************************************************************************
'*  関数名　　: Sub asEdithtml() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/04/06 Rev 10.4.6 FCｼﾞｰ/ｻﾞｰ/SVR機能対応 店舗検索・閉店店舗対応 by tamura
'************************************************************************
	dim aplngIdx
	Dim apOnloadEvent
	
	'(システム年・月)
	apintYear  = DatePart("yyyy",apstrSysDate)	
	apintMonth = DatePart("m",apstrSysDate)			
	
	'企業 - 店舗セレクトボックスの関連を作成
	if Session("PROCID") = "GER091" or Session("PROCID") = "GER092" then
		cgstrSecondValueNm	= "valTenpo"								'リストボックスVALUE JAVA格納配列名
		cgstrSecondTextNm = "txtTenpo"									'リストボックスTEXT JAVA格納配列名
		cgstrSecondCountNm	= "cntTenpo"								'リスト店舗毎カウント JAVA格納配列名
		call csMoveArray(apstrKigyoData,cgintFirst)						'配列セット(企業)
		call csMoveArray(apstrTenpoData,cgintSecond)					'配列セット(店舗)
		'配列セット
		if Session("PROCID") = "GER091" then
			call csMakeSecondArray(apstrTenpoResult,aplngKigyoCnt,0,0,1,2)	
		else
			call csMakeSecondArray(apstrTenpoResult,aplngKigyoCnt,2,3,1,2)
		end if
		call csChgSecondListValue
	end if
	
	'onloadｲﾍﾞﾝﾄ設定
	if Session("PROCID") = "GER091" or Session("PROCID") = "GER092" then
		apOnloadEvent = "onload='csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);'"
	else
		apOnloadEvent = ""
	end if
%>
<body <%=apOnloadEvent%> onunload="asWindowChk();">
    <form name="frmSearch" method="post" action="keisai.asp" target="main">
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>
		
	<table align="center" width="400px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor=<% = GE_TABLE_BORDERCOLOR %> 
		 bordercolordark=<% = GE_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = GE_TABLE_BORDERCOLORLIGHT %>>
    <tr height="24"> 
		<td nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>年月</font></td>
		<td nowrap HEIGHT="20px" bgcolor=<% = GE_TABLE_FIELD %> >
			<!--年-->
			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px">
			<%
			for aplngIdx = apintYear - 2 to  apintYear + 2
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
			<select size="1" name="Taisho_Month" style="HEIGHT: 20px; WIDTH: 40px">
			<%
			for aplngIdx = 1 to  12
		
				if aplngIdx = apintMonth then	'システム月か？%>
					<option value="<%= right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月</td>
			<td nowrap width="80px" bgcolor="<% = GE_TABLE_FIELD %>">
			<input type="button" name="resBtn"style="WIDTH:100%" value="入力リセット" onclick="reset();"></td></tr>
<!--企業名-->
<%	if Session("PROCID") = "GER090" then %>
	<input type="hidden" name="selKigyo" value="<%=aplngKigyoCd%>">
<% end if	%>
<%	if Session("PROCID") = "GER091" then	%>
	<tr height="21px">
		<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
			<font color="white">企業名(R)</font>
		</td>
		<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="2">
			<select size="1" id="KigyoCdList" name="selKigyo" style="WIDTH:100%" align="left" onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);asOnChangeSelKigyo();">
			<%
			call csMakeList(apstrKigyoData,0,1,null,false,aplngKigyoCnt)
			%>	
			</select>
		</td>
	</tr>
<% end if	%>
<%	if Session("PROCID") = "GER092" then	%>
		<tr>
			<td nowrap bgcolor="<% = GE_TABLE_TITLE %>">
				<font color="white">企業名(E)</font>
			</td>
			<td nowrap bgcolor="<% = GE_TABLE_FIELD %>" colspan="3">
				<select size="1" id="KigyoCdList" name="selKigyo" style="width:100%" align="left"
					    onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);asOnChangeSelKigyo();">
					<%Call csMakeList(apstrKigyoData,0,1,Null,false,aplngKigyoCnt)%>
				</select>
			</td>
		</tr>
<% end if	%>
<%	if Session("PROCID") = "GER093" then	%>
	<input type="hidden" name="selKigyo" value="0">
<% end if	%>
<!--店舗名-->
<%	if cint(agintKbn)=1 then	%>
  <tr height="22">
		<td width="80px" nowrap bgcolor=<% = GE_TABLE_TITLE %>><font color=white>店舗</font></td> 
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="220px">
			<select name="selTenpo" style="WIDTH:100%" multiple size="3">

<%	if Session("PROCID") = "GER090" then	%>
		<option value="NOSELECT" selected>選択なし</option>
		<%For aplngIdx=0 To apintTenpoCnt-1%>
			<option value="<% = apstrTenpoData(0,aplngIdx)%>"><% = apstrTenpoData(1,aplngIdx) %></option>
		<%Next%>
<%	end if
	if Session("PROCID") = "GER091" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER092" then
%>				<option selected value="NOSELECT">選択なし</option>
<%	end if
	if Session("PROCID") = "GER093" then
		call csMakeList(apstrTenpoData,0,1,"NOSELECT",true,apintTenpoCnt)
	end if	%>
			</select>
		</td>
<!--店舗検索ボタン-->	
		<td nowrap bgcolor=<% = GE_TABLE_FIELD %> width="80px">
<%	if Session("PROCID") = "GER090" then	%>
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo"
				   onclick="csOpenTenpoSubWinS_multiChk('frmSearch.selTenpo',<%=aplngKigyoCd%>,'<%=agstrKitenbi%>','',0)">
<%	else	%>
			<input type="button" value="店舗検索" style="width:100%" name="btnSearchTenpo" 
				   onclick="asOnClickSearchTenpo(<%=aplngKigyoCd%>,'<%=agstrKitenbi%>')">
<%	end if	%>
		</td>
	</tr>
<%	else	%>
	<input type="hidden" name="selTenpo" value="<% = aplngTenpoCd %>">
<%	end if	%>
	</tr>
	</table>
	</td></tr></table>
	</form>

</body>
<%
end sub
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
'*  更新履歴　: 2001/12/19 Ver 001 版数を001とする  by にしむら
'*  更新履歴　: 2010/04/06 Rev 10.4.6 FCｼﾞｰ/ｻﾞｰ/SVR機能対応  by tamura
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "企業マスタに必要なデータが存在しませんでした"
	case 2
		apstrMsg = "店舗マスタが登録されていません"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
	end select
	
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "../ger090/error.asp?errorMsg=<% = apstrMsg %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
	
end sub
%>

