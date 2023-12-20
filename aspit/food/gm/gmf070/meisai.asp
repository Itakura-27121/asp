<%@ Language=VBScript %><% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
const NAME_MAXLENGTH=20
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp" -->
<%
'************************************************************************
'*  ファイル名      : meisai.asp
'*  機能概要        : 明細画面を表示
'*  備考            :
'*  更新履歴        : 2001/02/02 Ver 001 ?A???d001?A??E?e  by ?c??
'*                  : 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'*                  : 2015/04/14 Rev 15.4.14 "部門名称"における禁則文字種の追加 by 藤本
'*            　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'*                  : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'*               　 : Rev 23.12.18 V2A9-847 請求書システムへのマスタ連携仕様変更対応（s-1258）by メーダーヴィ
'************************************************************************


	'ﾌｨｰﾙﾄﾞ用変数
	Dim aglngTenpoCd		'店舗コード
	Dim agstrTenpoNm		'店舗名称
	Dim aglngBumonCd		'部門コード
	Dim agstrBumonNm		'部門名称

	Dim agstrTenpoData()	'店舗検索結果データ
	Dim aglngTotalData		'店舗検索データ総数
	Dim agstrResultFlg		'検索結果フラグ
	Dim agintPhase			'ﾌｪｰｽﾞ
	Dim aglngKigyoCd		'企業コード
	Dim agstrBumonKana		'部門かな名称
'add sta Rev 10.12.1
	Dim apstrHiduke			'終了日付
'add end Rev 10.12.1
	
    Const P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST = 7   '見締め発注データが存在する

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'ﾌｨｰﾙﾄﾞ設定
	aglngTenpoCd = Request("hidTenpoCd")	'店舗コード
	agstrTenpoNm = Request("hidTenpoNm")	'店舗名称
	aglngBumonCd = Request("hidBumonCd")	'部門コード
	agstrBumonNm = Request("hidBumonNm")	'部門名称
	aglngKigyoCd = Session("wk_ComCD")		'企業コード
	agstrBumonKana = Request("hidBumonKana")'部門ｶﾅ名称
	apstrHiduke  = Request("hidHiduke")		'終了日付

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
	'登録キャンセル時時表示
		call asShinkiHTML	
	Case 4
	'複写登録
		call asShinkiHTML
	Case 7
	'データ削除終了
        'DB接続
        If cfConnectDatabase Then
            '未締め発注データチェック
            If Not afCheckMishimeHacchuData() Then
                'DB接続解除
                Call cfCloseDatabase
                Exit Sub
            End If
            call asDelHTML
            'DB接続解除
            Call cfCloseDatabase
        Else
            'DB接続エラー
            Call asDisplayMsg(99)
            Exit Sub
        End If	
	Case 8
	'データ登録終了
		call asTourokuHTML
	Case 9
	'データ更新終了
		call asKoushinHTML
	End select
End sub
%>

<%
Sub asHTML_HEADDER()
'************************************************************************
'*  関数名　　: asHTML_HEADDER
'*  機能概要　: HTML文(ﾍｯﾀﾞｰ部)作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/08 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'*            : Rev 15.4.14 "部門名称"における禁則文字種の追加 by 藤本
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

<%
	call csFuncChkSQL
	call csFuncChkSQL_Master
%>

//更新データチェック
function afChkKakunin()
{
	//店舗ブランクチェック
	<% csIsBlank "document.frmKakunin.hidTenpoCd","店舗名称" %>
	//部門名ブランクチェック
	csFuncChkSQL_Master(document.frmKakunin.hidBumonNm);	//部門名については禁則文字 ( & , ' " < > ) 削除
	<% csIsBlank "document.frmKakunin.hidBumonNm","部門名称" %>
	//部門名文字数チェック
	<% csChkLength "document.frmKakunin.hidBumonNm",NAME_MAXLENGTH %>	
	//部門ｶﾅ名ブランクチェック
	<% csIsBlank "document.frmKakunin.hidBumonKana","部門ｶﾅ名称" %>
//add sta Rev 10.12.1
	//部門ｶﾅ名全角から半角へ変更
	<% csToHankaku "document.frmKakunin.hidBumonKana" %>
	//半角かどうかﾁｪｯｸ
	if (csFuncChkZenkaku(document.frmKakunin.hidBumonKana)==false){return false;}
//add end Rev 10.12.1
	//部門ｶﾅ名文字数チェック
	<% csChkLength "document.frmKakunin.hidBumonKana",NAME_MAXLENGTH %>

//add sta Rev 10.12.1
var jYear
var jMonth
var jDay
//終了日付チェック
	//全角から半角へ変更
	<% csToHankaku "document.frmKakunin.txtYear" %>
	//数値チェック
	<% csIsCode "document.frmKakunin.txtYear" %>
	
	jYear  = document.frmKakunin.txtYear.value;
	jMonth = document.frmKakunin.selMonth.value;
	jDay   = document.frmKakunin.selDay.value;
	if (jYear != "" || jMonth != "00" || jDay != "00"){
	//日付が全て入力されている場合、妥当性ﾁｪｯｸ
		<% csChkDate "document.frmKakunin.txtYear", _
					 "document.frmKakunin.selMonth", _
					 "document.frmKakunin.selDay" %>
	}else{
		if (jYear == "" && jMonth == "00" && jDay == "00"){
		//全て未入力の場合は、ｽﾙｰ
		}else{
		//どれか1つが未入力
			alert("日付の設定が誤っています");
			document.frmKakunin.txtYear.focus();
			return false;
		}
	}
//add end Rev 10.12.1
	return true;
}


//項目データチェック(SQLチェックのみ)(複写ボタン押下時に使用)
function afChkAllKoumokuSql()
{
	csFuncChkSQL(document.frmKakunin.hidTenpoCd)			//店舗名チェック
	csFuncChkSQL_Master(document.frmKakunin.hidBumonNm);	//部門名チェック
	csFuncChkSQL(document.frmKakunin.hidBumonKana);			//部門ｶﾅ名チェック
	csFuncChkSQL(document.frmKakunin.txtYear);				//終了日付チェック
}



//add sta Rev 10.12.1
	//半角かどうかをﾁｪｯｸする関数呼出し
	<%call csFuncChkZenkaku %>
//add end Rev 10.12.1

//新規登録＆複写登録データチェック
function afChkShinki()
{
	//部門CDブランクチェック
	<% csIsBlank "document.frmKakunin.hidBumonCd","部門コード" %>
	//部門CDを全角から半角へ変換
	<% csToHankaku "document.frmKakunin.hidBumonCd" %>
	//部門CD数値チェック
	<% csIsCode "document.frmKakunin.hidBumonCd" %>
	//店舗名称ブランクチェック,店舗名称文字数チェック
	if (afChkKakunin()==false){return false};
	return true;
}

//店舗名称の取得
function afSendTenpoNm()
{
	//店舗名称の取得
	document.frmKakunin.hidTenpoNm.value = document.frmKakunin.hidTenpoCd[document.frmKakunin.hidTenpoCd.selectedIndex].text;
}

//add sta Rev 10.12.1
//ﾎﾞﾀﾝ押下後のdisabled制御
function asBtnDisable(jMode){
	if (jMode==1){
		//更新時は削除・複写登録ﾎﾞﾀﾝもdisable
		document.frmKakunin.button2.disabled = true;
		document.frmKakunin.btnCopyAdd.disabled = true;
	}
	document.frmKakunin.button1.disabled = true;
}
//add end Rev 10.12.1

//-->
</script>
<%
end sub
%>

<%
sub asGetMeisai()
'************************************************************************
'*  関数名　　: asGetMeisai() 
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/09 Ver 001 版数を001とする  by 山村
'************************************************************************
	
	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr ="Select 店舗CD,店舗名称 from M_店舗 where 店舗CD = " & aglngTenpoCd & " and M_店舗.企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn
	
'add sta Rev 10.12.1
	If err <> 0 Then
	'DBｴﾗｰ処理
		Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
		Call asDisplayMsg(99)
		Exit Sub
	End If
'add end Rev 10.12.1
	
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
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4"><strong>店舗コード「<% = aglngTenpoCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
	<%
		exit sub
	end if
	objRS.close
	set objRS=nothing

	'データベース接続
	call cfConnectDatabase
	
	'SQL文作成
	xStr ="Select M_部門.店舗CD,M_部門.部門CD,M_部門.部門名称,M_店舗.店舗名称,M_部門.部門ｶﾅ名称 " &_
		  ",ISNULL(M_部門.終了日付,'9999/99/99') AS 終了日付 " &_
	      "from M_部門 inner join M_店舗 on M_部門.店舗CD = M_店舗.店舗CD and M_部門.企業CD = M_店舗.企業CD " & _
		  "where M_部門.店舗CD = " & aglngTenpoCd & " and M_部門.部門CD = " & aglngBumonCd & " and M_部門.企業CD = " & aglngKigyoCd
	
	objRS.Open xStr,objConn

'add sta Rev 10.12.1
	If err <> 0 Then
	'DBｴﾗｰ処理
		Call csOutputLogTxt(Err.Number, "asGetMeisai(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
		Call asDisplayMsg(99)
		Exit Sub
	End If
'add end Rev 10.12.1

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
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center>
					<font color="red" size="4"><strong>部門コード「<% = aglngBumonCd %>」は、他のユーザにより<br>
					データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		agstrTenpoNm = objRS("店舗名称")		'店舗名称
		agstrBumonNm = objRS("部門名称")		'部門名称
		agstrBumonKana = objRS("部門ｶﾅ名称")	
		apstrHiduke  = objRS("終了日付")
		call asMeisaiHTML
	end if
	call cfCloseDatabase
end sub
%>

<%
Sub asMeisaiHTML()
'************************************************************************
'*  関数名　　: Sub asMeisaiHTML() 
'*  機能概要　: 明細表示時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'*            : Rev 15.4.14 "部門名称"における禁則文字種の追加 by 藤本
'************************************************************************
Dim apstrEnable
Dim xIdx		'ｶｳﾝﾀ
Dim xYear		'終了日付(年)
Dim xMonth		'終了日付(月)
Dim xDay		'終了日付(日)
Dim xSelect		'終了日付selected
Dim xhidHiduke	'終了日付hidden値

	'HTML作成
	call asHTML_HEADDER
	if cstr(Session("ComType"))=CON_ASPIT then
		apstrEnable=""
	else
		apstrEnable="disabled"
	end if
%>
	<body OnLoad="frmKakunin.hidBumonNm.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td NOWRAP align="center">			
			<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table WIDTH="385px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="0" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗コード</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = aglngTenpoCd %></label>
						<input type="hidden" name="hidTenpoCd" value="<% =aglngTenpoCd %>"></td></tr>
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<label><% = agstrTenpoNm %></label>
						<input type="hidden" name="hidTenpoNm" value="<% = agstrTenpoNm %>"></td></tr>
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門コード</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">&nbsp;<% = aglngBumonCd %>
						<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>"></td></tr>
				<tr>
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonNm" value="<% = agstrBumonNm %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>   				
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門ｶﾅ名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonKana" value="<% = agstrBumonKana %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<!-- add sta Rev 10.12.1 -->
				<!-- 終了日付 -->
				<tr>   				
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日付</font></td>
					<%If Cstr(apstrHiduke) = "9999/99/99" Or Cstr(apstrHiduke) = "" Then
						'終了日付が無い場合
						xYear  = ""
						xMonth = "0"
						xDay   = "0"
						xSelect = "selected"
						xhidHiduke = ""
					Else
						'終了日付が有る場合
						xYear  = Left(apstrHiduke,4)
						xMonth = Mid(apstrHiduke,6,2)
						xDay   = Right(apstrHiduke,2)
						xSelect = ""
						xhidHiduke = Cstr(apstrHiduke)
					End If%>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%'年%>
						<input type="text" maxlength="4" name="txtYear" style="text-align:left;HEIGHT:20px;WIDTH:40px"
						 value="<%=xYear%>">年
						<%'月%>
						<select size="1" name="selMonth" style="HEIGHT:20px;WIDTH:40px">
								<option value="00" <%=xSelect%>> </option>
						<%For xIdx = 1 To  12
							If Cint(xIdx) = Cint(xMonth) Then%>
								<option value="<%=Right("00" & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
								<option value="<%=Right("00" & xIdx,2)%>"><%=xIdx%></option>
							<%End If			
						Next%>
						</select>月
						<%'日%>
						<select size="1" name="selDay" style="HEIGHT:20px;WIDTH:40px">
								<option value="00" <%=xSelect%>> </option>
						<%For xIdx = 1 To  31
							If Cint(xIdx) = Cint(xDay) Then%>
								<option value="<%=Right("00" & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
								<option value="<%=Right("00" & xIdx,2)%>"><%=xIdx%></option>
							<%End If			
						Next%>
						</select>日
						<input type="hidden" name="hidHiduke" value="<%=xhidHiduke%>">
					</td>
				</tr>
				<!-- add end Rev 10.12.1 -->
				</table>
				<!-- add sta Rev 10.12.1 -->
				<table align="center" border="0" cellPadding="0" cellSpacing="0" width="340px">
				<tr>
					<td nowrap>
						<font color="red">※終了日付以降、発注条件設定には表示されません。</font>
					</td>
				</tr>
				</table>
				<!-- add end Rev 10.12.1 -->
				<p>
				<table align="center" border="0" cellPadding="0" cellSpacing="2" width="340px">
				<tr>
					<td>
						<input type="button" value="更新" style="HEIGHT: 25px; WIDTH: 110px" id="button1" name="button1"
						 onclick="frmKakunin.hidPhase.value=9;if (afChkKakunin()){frmKakunin.hidPhase.value=9;asBtnDisable(1);frmKakunin.submit();}"></td>
					<td>
						<input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="reset1"></td>
					<td>
						<input type="button" value="削除" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();frmKakunin.hidPhase.value=7;asBtnDisable(1);frmKakunin.submit();" id="button2" name="button2" <%=apstrEnable%>></td>
					<td align="center">
						<input type="button" value="複写登録" style="HEIGHT: 25px; WIDTH: 110px" onclick="afChkAllKoumokuSql();frmKakunin.action='meisai.asp';frmKakunin.hidPhase.value=4;asBtnDisable(1);frmKakunin.submit();" name="btnCopyAdd"></td>
				</table>
			</form></td></tr>
		</table>
	</body>
	</html>

<%
end sub
%>

<%
Sub asShinkiHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  機能概要　: 新規・複写登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
Dim xIdx		'ｶｳﾝﾀ
Dim xYear		'終了日付(年)
Dim xMonth		'終了日付(月)
Dim xDay		'終了日付(日)
Dim xSelect		'終了日付selected

'HTML作成
	'M_店舗検索
	'SQL文
	xStr = "Select 店舗CD,店舗名称 from M_店舗 where M_店舗.企業CD = " & aglngKigyoCd & " order by 店舗CD"
	
	'検索データの取得
	agstrResultFlg = cfMkArraySearchData(xStr,aglngTotalData,agstrTenpoData,True)
		
	select case agstrResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		 call asNullHTML_TenpoM
	case SQL_NG
	'Dbエラー時処理
'add sta Rev 10.12.1
		Call csOutputLogTxt(Err.Number, "asShinkiHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
'add end Rev 10.12.1
		call asErrorHTML_TenpoM
	end select
	
	call asHTML_HEADDER
%>
	<body OnLoad="frmKakunin.hidTenpoCd.focus();">
		<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
		<tr align="center">
			<td nowrap align="center">
				<form action="kakunin.asp" method="post" name="frmKakunin" target="fraMeisai" onsubmit="return false">
				<input type="hidden" name="hidPhase">
				<table width="385px" height="26px" ALIGN="center" border="1" cellspacing="0" cellpadding="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
				<tr>
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">店舗名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<select size="1" id="GinkoCdList" name="hidTenpoCd" style="HEIGHT: 22px; WIDTH: 260px">
						<%
							call csMakeList(agstrTenpoData,0,1,aglngTenpoCd,False,aglngTotalData)
						%>	
						</select>
						</td></tr>
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門コード</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonCd" style="text-align:right" style="HEIGHT: 22px; WIDTH: 50px" maxlength="4" value="<%=aglngBumonCd%>">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr> 
				<tr>
					<td width="80px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門名称</font></td>
					<td nowrap width="305px" bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonNm" style="HEIGHT: 22px; WIDTH: 260px" value="<%=agstrBumonNm%>" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>                                         
				<tr>   				
				    <td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門ｶﾅ名称</font></td>
				    <td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<input name="hidBumonKana" value="<% = agstrBumonKana %>" style="HEIGHT: 22px; WIDTH: 260px" maxlength="20">
						<img src="../../common/images/necessary.gif" WIDTH="41" HEIGHT="17"></td></tr>
				<!-- add sta Rev 10.12.1 -->
				<!-- 終了日付 -->
				<tr>   				
					<td width="80px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">終了日付</font></td>
					<%If Cstr(apstrHiduke) = "9999/99/99" Or Cstr(apstrHiduke) = "" Then
						'終了日付が無い場合
						xYear  = ""
						xMonth = "0"
						xDay   = "0"
						xSelect = "selected"
					Else
						'終了日付が有る場合
						xYear  = Left(apstrHiduke,4)
						xMonth = Mid(apstrHiduke,6,2)
						xDay   = Right(apstrHiduke,2)
						xSelect = ""
					End If%>
					<td nowrap bgcolor="<% = MASTER_TABLE_FIELD %>">
						<%'年%>
						<input type="text" maxlength="4" name="txtYear" style="text-align:left;HEIGHT:20px;WIDTH:40px"
						 value="<%=xYear%>">年
						<%'月%>
						<select size="1" name="selMonth" style="HEIGHT:20px;WIDTH:40px">
								<option value="00" <%=xSelect%>> </option>
						<%For xIdx = 1 To  12
							If Cint(xIdx) = Cint(xMonth) Then%>
								<option value="<%=Right("00" & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
								<option value="<%=Right("00" & xIdx,2)%>"><%=xIdx%></option>
							<%End If			
						Next%>
						</select>月
						<%'日%>
						<select size="1" name="selDay" style="HEIGHT:20px;WIDTH:40px">
								<option value="00" <%=xSelect%>> </option>
						<%For xIdx = 1 To  31
							If Cint(xIdx) = Cint(xDay) Then%>
								<option value="<%=Right("00" & xIdx,2)%>" selected><%=xIdx%></option>
							<%Else%>
								<option value="<%=Right("00" & xIdx,2)%>"><%=xIdx%></option>
							<%End If			
						Next%>
						</select>日
					</td>
				</tr>
				<!-- add end Rev 10.12.1 -->
				</table>
				<!-- add sta Rev 10.12.1 -->
				<table align="center" border="0" cellPadding="0" cellSpacing="0" width="340px">
				<tr>
					<td nowrap>
						<font color="red">※終了日付以降、発注条件設定には表示されません。</font>
					</td>
				</tr>
				</table>
				<!-- add end Rev 10.12.1 -->
				<p>
				<table align="center" border="0" cellpadding="0" cellspacing="2" width="340px">
				  <td nowrap align="center">
					<input type="button" value="登録" style="HEIGHT: 25px; WIDTH: 110px" id="button1" name="btnTouroku"
					 onclick="afSendTenpoNm();frmKakunin.hidPhase.value=8;if (afChkShinki()){asBtnDisable(0);frmKakunin.submit();}"></td>
				  <td nowrap align="center"><input type="reset" value="入力リセット" style="HEIGHT: 25px; WIDTH: 110px" id="reset1" name="resInput"></td>
				</table>
				<input type="hidden" name="hidTenpoNm"></form></td></tr>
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
'*  機能概要　: データ更新時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
	Dim apintRecCont	'更新レコード件数
	Dim xHiduke			'終了日付
on error resume next
	
	'データベース接続
	call cfConnectDatabase
	
	xStr ="Select 部門名称,部門ｶﾅ名称,更新日付,ﾕｰｻﾞID from M_部門"
	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
	objRS.Open xStr,objConn,3,3

'add sta Rev 10.12.1
	If err <> 0 Then
	'DBｴﾗｰ処理
		Call csOutputLogTxt(Err.Number, "asKoushinHTML(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf070")
		Call asDisplayMsg(99)
		Exit Sub
	End If
'add end Rev 10.12.1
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
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>部門コード「<% = aglngBumonCd %>」は、他のユーザにより<br>
			データが削除されています</strong></font></center></td></tr>
			</table>
		</body>
		</html>
		<%
	else
		'データ更新
'		objRS("部門名称") = agstrBumonNm
'		objRS("部門ｶﾅ名称")	= agstrBumonKana 
'		objRS("更新日付") = cfSetdatetime()
'		objRS("ﾕｰｻﾞID") = Session("LogonID")
'		objRS.Update 
'add sta Rev 10.12.1
		'終了日付のｾｯﾄ
		If apstrHiduke = "" Then
			xHiduke = "9999/99/99"
		ELse
			xHiduke = apstrHiduke
		End If
'add end Rev 10.12.1
		xStr = "UPDATE M_部門 SET "
		xStr = xStr & "部門名称 = '" & agstrBumonNm & "',"
		xStr = xStr & "部門ｶﾅ名称 = '" & agstrBumonKana & "',"
'add sta Rev 10.12.1
		xStr = xStr & "終了日付 = '" & xHiduke & "',"
'add end Rev 10.12.1
		xStr = xStr & "ユーザID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd

		objConn.EXECUTE xStr,apintRecCont

		'HTML作成
		if err<>0 then
		'ﾒｯｾｰｼﾞ表示
			CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
			call asDisplayMsg(99)
		end if 
        
        call asDisplayMsg(6)

	end if

	'データベース接続解除
	call cfCloseDatabase
End sub
%>

<%
Function afCheckMishimeHacchuData()
'************************************************************************
'*  関数名      : Function afCheckMishimeHacchuData
'*  機能概要    : 未締め発注データチェック
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
    Dim xSql
    Dim xResultCode
    Dim xTemp

    afCheckMishimeHacchuData = False
    
    'SQL文
    xSql = ""
    xSql = xSql & " SELECT TOP 1 企業CD "
    xSql = xSql & " FROM H_発注F "
    xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd
    xSql = xSql & " AND 店舗CD = " & aglngTenpoCd
    xSql = xSql & " AND 部門CD = " & aglngBumonCd
    xSql = xSql & " AND 発注締ﾌﾗｸﾞ = 0 "
    xSql = xSql & " AND 発注数量 > 0 "

    xResultCode = cfGetSearchData(xSql,xTemp,False)
    Select Case xResultCode
    Case SQL_SUCCESS
        Call asDisplayMsg(P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST)
    Case SQL_DATA_NONE
        afCheckMishimeHacchuData = True
    Case Else
        'SQL_NG
        Call asDisplayMsg(99)
    End Select
    
End Function
%>

<%
Sub asDelHTML()
'************************************************************************
'*  関数名　　: Sub asDelHTML() 
'*  機能概要　: データ削除時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*      　　　: Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
	Dim apintRecCont	'更新レコード件数

on error resume next
	
	xStr ="DELETE from M_部門 where 店舗CD = " & aglngTenpoCd & " AND 部門CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
	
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

End sub
%>

<%
Sub asTourokuHTML()
'************************************************************************
'*  関数名　　: Sub asTourokuHTML() 
'*  機能概要　: データ登録時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/02/02 Ver 001 版数を001とする  by 東嶋
'*　　　　　　: 2010/12/01 Rev 10.12.1 終了日付を追加　by 神田
'************************************************************************
Dim apstrTemp		'検索結果格納変数
Dim apintRecCont	'更新レコード件数
Dim xHiduke			'終了日付
Dim systemDate      'システム日付
Dim datecomp        '終了日付とシステム日付の比較

on error resume next

	'M_店舗存在チェック
	xStr ="Select 店舗CD from M_店舗 "
	xStr = xStr & "where 店舗CD = " & aglngTenpoCd & " and 企業CD = " & aglngKigyoCd
	if cfGetSearchData(xStr,apstrTemp,true) <> SQL_SUCCESS then
		Response.Redirect ("../../common/errorselect.asp?errorCd=2")
		exit sub
	end if
	
	'データベース接続
	call cfConnectDatabase
	
	'データ重複チェック
	xStr ="Select 店舗CD,部門CD from M_部門"
	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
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
			<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
			<tr align="center">
				<td NOWRAP align="center">
				<center><font color="red" size="4"><strong>部門コード「<% = aglngBumonCd %>」は登録済みです</strong></font>
				<p>
			<form action="meisai.asp" method="post" target="fraMeisai">
				<input type="hidden" name="hidPhase" value="3">
				<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
				<input type="hidden" name="hidBumonCd" value="<% = aglngBumonCd %>">
				<input type="hidden" name="hidBumonNm" value="<% = agstrBumonNm %>">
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
'	xStr ="Select 企業CD,店舗CD,部門CD,部門名称,部門ｶﾅ名称,ユーザID,更新日付 from M_部門"
'	xStr = xStr & " where 店舗CD = " & aglngTenpoCd & " and 部門CD = " & aglngBumonCd & " and 企業CD = " & aglngKigyoCd
'	objRS.Open xStr,objConn,3,3
	
	'データ登録
'	objRS.AddNew 
'	objRS("企業CD") = aglngKigyoCd
'	objRS("店舗CD") = aglngTenpoCd
'	objRS("部門CD") = aglngBumonCd
'	objRS("部門名称") = agstrBumonNm
'	objRS("部門ｶﾅ名称")	= agstrBumonKana 
'	objRS("更新日付") = cfSetdatetime() 
'	objRS("ﾕｰｻﾞID") = Session("LogonID")
'	objRS.Update
'add sta Rev 10.12.1
		'終了日付のｾｯﾄ
		If apstrHiduke = "" Then
			xHiduke = "9999/99/99"
		ELse
			xHiduke = apstrHiduke
		End If
'add end Rev 10.12.1

	xStr = "INSERT INTO M_部門 ("
	xStr = xStr & "企業CD,店舗CD,部門CD,部門名称,部門ｶﾅ名称,"
'add sta Rev 10.12.1
	xStr = xStr & "終了日付,"
'add end Rev 10.12.1
	xStr = xStr & "ユーザID,更新日付"
	xStr = xStr & ") VALUES ("
	xStr = xStr & aglngKigyoCd & ","
	xStr = xStr & "'" & aglngTenpoCd & "',"
	xStr = xStr & "'" & aglngBumonCd & "',"
	xStr = xStr & "'" & agstrBumonNm & "',"
	xStr = xStr & "'" & agstrBumonKana & "',"
'add sta Rev 10.12.1
	xStr = xStr & "'" & xHiduke & "',"
'add end Rev 10.12.1
	xStr = xStr & "'" & Session("LogonID") & "',"
	xStr = xStr & "'" & cfSetDateTime() & "')"

	objConn.EXECUTE xStr,apintRecCont

	'HTML作成
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		CALL csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call asDisplayMsg(99)
	end if

     'システム日付の２か月前の日付（YYYY/MM/DD）フォーマット

     systemDate = Format(DateAdd("m",-2,now()),"yyyy/mm/dd")
     
     datecomp = StrComp(systemDate,xHiduke)

     If datecomp = -1 OR datecomp = 0 Then

        'PM_請求システム連携_請求階層3プロシージャ実行
        If Not(afProcedureSeikyuKaiso3()) Then
            call asDisplayMsg(99)
            Exit sub
        else
            CALL csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		    call asDisplayMsg(4)
	    End If
    else
        call asDisplayMsg(4)
     End If
	
	'データベース接続解除
	call cfCloseDatabase
	
End sub
%>

<%
function afProcedureSeikyuKaiso3()
'************************************************************************
'*  関数名      : function afProcedureSeikyuKaiso3()
'*  機能概要    : プロシージャ実行して(aspitdbext2012.aspit_seikyu.dbo.M_請求階層3)データ更新
'*  引数        : 無し
'*  戻り値      : True : 成功  ,  False : 失敗
'*  備考        :
'*  更新履歴    : Rev 23.2.7　V2A9-458 請求システムID発行・紐付け機能（s-1203）by メーダーヴィ
'************************************************************************
	Dim xSql
	Dim apstrDetail

    afProcedureSeikyuKaiso3 = false

    On Error Resume Next

    'プロシージャを実行
    xSql = ""
	xSql = xSql & "EXEC [dbo].[PM_請求システム連携_請求階層3] "
	xSql = xSql & " @numUserKbn=3"
	xSql = xSql & ",@numKaisou1Cd=" &aglngKigyoCd 
    xSql = xSql & ",@numKaisou2Cd=" &aglngTenpoCd 
    xSql = xSql & ",@numKaisou3Cd=" &aglngBumonCd

    'クエリ実行
	objConn.execute xSql

    'DBエラー発生時処理
	If err<>0 Then
		apstrDetail = "afProcedureSeikyuKaiso3(meisai.asp):" & err.Description & "【SQL】" & xSql
		Call csOutputLogTxt(err.number, apstrDetail, "Error", Session("PROCID"))
        Call csInsErrLog(2, "請求システムマスタ連携_異常終了。[PM_請求システム連携_請求階層3]の再実行が必要です。【SQL】："& xSql)
		apintErrCd = 99
		Exit Function
	End If

    afProcedureSeikyuKaiso3 = true

End function
%>


<%
Sub asNullHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asNullHTML_TenpoM() 
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
	%>
	<script language="JavaScript">
	<!--
	function afTenpoM_NONE_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=店舗マスタに該当データがありませんでした";
	}
	-->
	</script>
	<body onload="afTenpoM_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_TenpoM()
'************************************************************************
'*  関数名　　: Sub asErrorHTML_TenpoM() 
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: 2000/02/01 Ver 001 版数を001とする  by 東嶋
'************************************************************************

	'HTML作成
%>
	<script language="JavaScript">
	<!--
	function afTenpoM_ERROR_HTML()
	{
		parent.location.href="TenpoMdata_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="afTenpoM_ERROR_HTML();">
	</body>
	</html>
<%	
end sub
%>
<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'*            : Rev 17.9.5 No.17_020 発注締不正データ防止完全対応(s-14) by 吉村み
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case P_CON_RESULT_CODE_MISHIME_HACCHU_DATA_EXIST
		apstrMsg = "該当の店舗・部門にて未締の発注データが存在します。<br>発注を取り消すか、締め時間が過ぎてから改めて削除してください。"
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




