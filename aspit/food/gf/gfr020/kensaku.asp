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
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2001/08/08 Ver 001 版数を001とする  by 大谷
'*              : 2006/03/01 Rev 6.3.10 週計表示対応 by 安倍
'*              : 2010/04/07 Rev 10.4.7 閉店店舗非表示対応 by 田坂
'*              : 2010/04/16 Rev 10.4.16 SVR機能追加 by 田坂
'*              : 2010/04/22 Rev 10.4.22 店舗選択必須チェック追加 by 田坂
'*              : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'*              : 2011/05/16 Rev 11.5.16 金額赤字表示機能を追加
'*              :                        月給人件費/交通費/ｶｳﾝﾄ金額を追加(ｳｲﾝｽﾞｼﾞｬﾊﾟﾝのみ対応) by 神田
'*              : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示） by 高木
'*              : Rev 21.12.10 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No6 by 吉村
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

//入力チェック(プレビューボタン押下時)
function afInputCheck()
{
    //年月チェック
	var xDate;
	//システム月以後はエラー
	xDate = document.frmKensaku.Taisho_Year.value + '/' + document.frmKensaku.Taisho_Month.value;
	if (frmKensaku.hidMonth.value<xDate){
		alert("未来日付は指定できません");
		return false;
	}
	
	//店舗名
    if (String(frmKensaku.hidTenpoKbn.value) != "0"){
    //店舗ログイン以外
	    if (frmKensaku.selTenpo.selectedIndex == -1){
	        frmKensaku.selTenpo.focus();
	    	alert("店舗名を選択してください");
	        return false;
	    }
	}

	//ﾗｼﾞｵﾎﾞﾀﾝ再設定(交通費/ｶｳﾝﾄ金額)
	if (document.frmKensaku.rdoKoutuuhi){
		if (document.frmKensaku.rdoKoutuuhi[0].checked == true){
			document.frmKensaku.hidKoutuuhi.value = 0;
		}else{
			document.frmKensaku.hidKoutuuhi.value = 1;
		}
	}else{
		document.frmKensaku.hidKoutuuhi.value = 1;
	}
	if (document.frmKensaku.rdoCountMoney){
		if (document.frmKensaku.rdoCountMoney[0].checked == true){
			document.frmKensaku.hidCountMoney.value = 0;
		}else{
			document.frmKensaku.hidCountMoney.value = 1;
		}
	}else{
		document.frmKensaku.hidCountMoney.value = 1;
	}

	return true;
}

// 経費表示区分ラジオボタン選択地設定
function asSetKeihiHyoujiKbn(apValue)
{
	document.frmKensaku.hidKeihiHyoujiKbn.value = apValue;
}

// 人件費表示区分ラジオボタン選択値設定
function asSetJinkenhiHoujiKbn(apValue)
{
	document.frmKensaku.hidJinkenhiHyoujiKbn.value = apValue;
}

// 週計ラジオボタン選択値設定
function asSetSyuuKei(apValue)
{
	document.frmKensaku.hidSyuuKei.value = apValue;
}

// 金額表示区分ラジオボタン選択値設定
function asSetKingakuKbn(apValue)
{
	document.frmKensaku.hidKingakuKbn.value = apValue;
}

//交通費ラジオボタン選択値設定
function asSetKoutuuhi(vValue)
{
	document.frmKensaku.hidKoutuuhi.value = vValue;
}

//ｶｳﾝﾄ金額ラジオボタン選択値設定
function asSetCountMoney(vValue)
{
	document.frmKensaku.hidCountMoney.value = vValue;
}

// クッキーに値を保存
function asSetCookie()
{
	csSetCookie("DefaultKeihiHyoujiKbn", document.frmKensaku.hidKeihiHyoujiKbn.value);
	csSetCookie("DefaultJinkenhiHyoujiKbn", document.frmKensaku.hidJinkenhiHyoujiKbn.value);
	csSetCookie("DefaultSyuuKei", document.frmKensaku.hidSyuuKei.value);
	csSetCookie("DefaultKingakuKbn", document.frmKensaku.hidKingakuKbn.value);
	csSetCookie("DefaultKoutuuhi", document.frmKensaku.hidKoutuuhi.value);
	csSetCookie("DefaultCountMoney", document.frmKensaku.hidCountMoney.value);
}

// クッキー値を取得
function asGetCookie()
{
	// 経費表示区分
	document.frmKensaku.rdoKeihiHyoujiKbn.value = csGetCookie("DefaultKeihiHyoujiKbn");
	document.frmKensaku.hidKeihiHyoujiKbn.value = csGetCookie("DefaultKeihiHyoujiKbn");
	if(document.frmKensaku.rdoKeihiHyoujiKbn.value == 1) {
		document.frmKensaku.rdoKeihiHyoujiKbn[1].checked = true;
	} else {
		document.frmKensaku.rdoKeihiHyoujiKbn[0].checked = true;
	}
	// 人件費表示区分
	document.frmKensaku.rdoJinkenhiHyoujiKbn.value = csGetCookie("DefaultJinkenhiHyoujiKbn");
	document.frmKensaku.hidJinkenhiHyoujiKbn.value = csGetCookie("DefaultJinkenhiHyoujiKbn");
	if(document.frmKensaku.rdoJinkenhiHyoujiKbn.value == 1) {
		document.frmKensaku.rdoJinkenhiHyoujiKbn[1].checked = true;
	} else {
		document.frmKensaku.rdoJinkenhiHyoujiKbn[0].checked = true;
	}
	// 週計区分
	document.frmKensaku.rdoSyuuKei.value = csGetCookie("DefaultSyuuKei");
	document.frmKensaku.hidSyuuKei.value = csGetCookie("DefaultSyuuKei");
	if(document.frmKensaku.rdoSyuuKei.value == 1) {
		document.frmKensaku.rdoSyuuKei[1].checked = true;
	} else {
		document.frmKensaku.rdoSyuuKei[0].checked = true;
	}
	// 金額表示区分
	if (document.frmKensaku.rdoKingakuKbn){
		document.frmKensaku.rdoKingakuKbn.value = csGetCookie("DefaultKingakuKbn");
		document.frmKensaku.hidKingakuKbn.value = csGetCookie("DefaultKingakuKbn");
		if(document.frmKensaku.rdoKingakuKbn.value == 1) {
			document.frmKensaku.rdoKingakuKbn[1].checked = true;
		} else {
			document.frmKensaku.rdoKingakuKbn[0].checked = true;
		}
	}
	// 交通費
	if (document.frmKensaku.rdoKoutuuhi){
		document.frmKensaku.rdoKoutuuhi.value = csGetCookie("DefaultKoutuuhi");
		document.frmKensaku.hidKoutuuhi.value = csGetCookie("DefaultKoutuuhi");
		if(document.frmKensaku.rdoKoutuuhi.value == 1) {
			document.frmKensaku.rdoKoutuuhi[1].checked = true;
		} else {
			document.frmKensaku.rdoKoutuuhi[0].checked = true;
		}
	}
	// ｶｳﾝﾄ金額
	if (document.frmKensaku.rdoCountMoney){
		document.frmKensaku.rdoCountMoney.value = csGetCookie("DefaultCountMoney");
		document.frmKensaku.hidCountMoney.value = csGetCookie("DefaultCountMoney");
		if(document.frmKensaku.rdoCountMoney.value == 1) {
			document.frmKensaku.rdoCountMoney[1].checked = true;
		} else {
			document.frmKensaku.rdoCountMoney[0].checked = true;
		}
	}
}

//店舗検索ウィンドウclose
function afjWinClose(){
	if(window.subWin){
		window.subWin.close();
	}
}

//-->
</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード
Dim agstrSessionID				'セッションID

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agintTenpoKbn				'店舗区分（0：店舗 1:本部）
Dim agstrSql					'SQL文
Dim	agstrMonth					'今月度
Dim agstrTenpoData              '店舗データ

Dim apstrKijunbi                '基準日
Dim aglngKHKbnFlg				'金額表示区分判定ﾌﾗｸﾞ
Dim aglngKinkbn

	'店舗選択ウィンドウ
	Call csOpenTenpoSubWinS_multiChk()
	
	Call csSetCookie
	Call csGetCookie
	Call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*            : 2010/04/16 Rev 10.4.16 SVR機能追加 by 田坂
'*            : 2010/08/24 Rev 10.8.24 金額表示区分追加 by 樋野
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")
	agstrSessionID = session.SessionID
	
	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)

	'検索条件の店舗データ取得
	if Not (afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

	'金額表示区分の表示フラグを取得
	If (afGetKinKbn = False) Then
		Call asErrorHTML
		Exit Sub
	End If

	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/08/08 Ver 001 版数を001とする  by 大谷
'*            : 2010/04/16 Rev 10.4.16 SVR機能追加 by 田坂
'*            : 2010/08/24 Rev 10.8.24 金額表示区分 by 樋野
'*            : Rev 12.12.19 ウインズ独自の処理を削除（交通費、ｶｳﾝﾄ金額表示） by 高木
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apstrTempDay
	
	'年始め、終わりセット
	apintYear_First = DatePart("yyyy",dateadd("yyyy",-2,agstrSysDate))
	apintYear_Last = left(agstrSysDate,4) + 1
	
	apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit sub
	end select

	apstrTempDay=cfSetDatetime
	
	call csGetGetudo(apstrTempDay,apstrTemp(0,0),apstrTemp(1,0),agstrMonth)	'月度取得
	
	apintYear = year(agstrmonth)
	apintMonth = month(agstrmonth)


%>

	<!--HTML本文開始-->
	<body onload="asGetCookie();frmKensaku.Taisho_Year.focus();" onunload="afjWinClose();">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">

	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<!--検索条件-->
	<table ALIGN="center" WIDTH="420px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
		bordercolor="<% = GF_TABLE_BORDERCOLOR %>"
		bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">対象月</font>
		</td>
		<td nowrap height="20px" bgcolor="<% = GF_TABLE_FIELD %>">
			<!--年-->
			<select size="1" name="Taisho_Year" style="height: 20px; width: 55px">
			<%
			for aplngIdx = apintYear_First to  apintYear_Last
				if (aplngIdx = apintYear) then	'システム年か？%>
					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
				end if			
			next 
			%>
			</select>
			年
			<!--月-->
			<select size="1" name="Taisho_Month" style="height: 20px; width: 40px">
			<%
			for aplngIdx = 1 to  12
		
				if (aplngIdx = apintMonth) then	'システム月度か？%>
					<option value="<%=right("00" & aplngIdx,2)%>" selected><%=aplngIdx%></option>
				<%else%>
					<option value="<%=right("00" & aplngIdx,2)%>"><%=aplngIdx%></option><%
				end if
			next 
			%>
			</select>
			月度
		</td>
	</tr>
<%
	'本部 
	if agintTenpoKbn = "1"  then
%>
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE_SEARCH %>">
			<table width="100%" border="0" cellpadding="0" cellspacing="0" style="padding:0; margin:0; cursor:pointer;"
			 onclick="csOpenTenpoSubWinS_multiChk('frmKensaku.selTenpo',<%=aglngKigyoCd%>,'<%=apstrKijunbi%>',0,0)">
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
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<select name="selTenpo" style="WIDTH:100%" multiple size="4">
				<option selected value="NOSELECT">選択無し</option>
			<%
				for i=0 to agvalTblCnt-1
			%>
					<option value="<% = agvalTblData(0,i) %>"><%= agvalTblData(1, i)%></option>
			<%
				next
			%>
			</select>
		</td>
	</tr>
<%
    '店舗
  	else
%>
			<input type="hidden" name="hidTenpoCd" value="<% = aglngTenpoCd %>">
<%
	end if
%>
	<!-- 経費表示区分 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">経費表示区分</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoKeihiHyoujiKbn" value="0" onclick="asSetKeihiHyoujiKbn(0)">予算
			<input type="radio" name="rdoKeihiHyoujiKbn" value="1" onclick="asSetKeihiHyoujiKbn(1)">実績
		</td>
	</tr>
	<tr>
	<!-- 人件費表示区分 -->
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">人件費表示区分</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoJinkenhiHyoujiKbn" value="0" onclick="asSetJinkenhiHoujiKbn(0)">勤怠
			<input type="radio" name="rdoJinkenhiHyoujiKbn" value="1" onclick="asSetJinkenhiHoujiKbn(1)">経費
		</td>
	</tr>
	<!-- 週計 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">週計基点区分</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoSyuuKei" value="0" onclick="asSetSyuuKei(0)">週初曜日
			<input type="radio" name="rdoSyuuKei" value="1" onclick="asSetSyuuKei(1)">月初
		</td>
	</tr>
	<%'----- 金額表示区分 -----%>
	<%If (agintTenpoKbn = "1") Then%>
		<%If (aglngKHKbnFlg = 1)  Then%>
			<tr>
				<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
					<font color="white">金額表示区分</font>
				</td>
				<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
					<input type="radio" name="rdoKingakuKbn" value="0" onclick="asSetKingakuKbn(0)" checked>本部仕入金額
					<input type="radio" name="rdoKingakuKbn" value="1" onclick="asSetKingakuKbn(1)">店舗仕入金額
				</td>
			</tr>
			<input type="hidden" name="hidKingakuKbn">
		<%Else%>
			<input type="hidden" name="hidKingakuKbn" value="0">
		<%End If%>
	<%Else%>
			<input type="hidden" name="hidKingakuKbn" value="1">
	<%End If%>
	<!-- 交通費 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">交通費表示</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoKoutuuhi" value="0" onclick="asSetKoutuuhi(0);" checked>人件費に含む
			<input type="radio" name="rdoKoutuuhi" value="1" onclick="asSetKoutuuhi(1);">表示しない
		</td>
	</tr>
	<!-- ｶｳﾝﾄ金額 -->
	<tr>
		<td nowrap width="100px" bgcolor="<% = GF_TABLE_TITLE %>">
			<font color="white">ｶｳﾝﾄ金額</font>
		</td>
		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
			<input type="radio" name="rdoCountMoney" value="0" onclick="asSetCountMoney(0);" checked>人件費に含む
			<input type="radio" name="rdoCountMoney" value="1" onclick="asSetCountMoney(1);">表示しない
		</td>
	</tr>
	<%'default値は人件費に含む(value=0)  ※実行時に値は設定し直す%>
	<input type="hidden" name="hidKoutuuhi" value="0">
	<input type="hidden" name="hidCountMoney" value="0">

	</table>

	</td>
	</tr>
		<input type="hidden" name="hidUserId"	value="<% = Session("LogonID") %>">
		<input type="hidden" name="hidKigyoCd"	value="<% = aglngKigyoCd %>">
		<input type="hidden" name="hidSessionId"value="<% = agstrSessionID %>">
		<input type="hidden" name="hidTenpoKbn"	value="<% = agintTenpoKbn %>">
		<input type="hidden" name="hidMonth"	value="<%=agstrMonth%>"> 
		<input type="hidden" name="hidTenpoData"value="<%=agstrTenpoData%>">
		<input type="hidden" name="hidKeihiHyoujiKbn">
		<input type="hidden" name="hidJinkenhiHyoujiKbn">
		<input type="hidden" name="hidSyuuKei">
	</table>
	
	</form>
	</body>

	</html>
<%

End Sub
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 1
		exit function
	case SQL_SUCCESS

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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
'*    　      : 2010/04/07 Rev 10.4.7 閉店店舗非表示対応 by 田坂
'*    　      : 2010/04/16 Rev 10.4.16 SVR機能追加 by 田坂
'************************************************************************
dim apstrSql	'SQL文
Dim apintidx
Dim xReturnValue

	afGetTenpo = false

	'基準日取得
	Select Case cfGetKijunbi(aglngKigyoCd, apstrKijunbi, True)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):基準日取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			agintError = 99
			Exit Function
	End Select
	
	'店舗配列取得
	Select Case Right(Session("PROCID"),1)
	Case "0"
	    '通常
	    '店舗区分取得
	    If Not (afGetTenpoKbn()) Then
	    	Call asErrorHTML
	    	Exit Function
	    End if
	
	    '本部以外の場合、店舗取得処理を行わない
	    If agintTenpoKbn <> "1" Then
	    	afGetTenpo = True
	    	Exit Function
	    End If
        
        '店舗配列を取得
    	xReturnValue = cfGetTenpo(aglngKigyoCd, apstrKijunbi, 0, agvalTblCnt, agvalTblData, True)
	Case "3"
	    'SVR
	    '担当店舗配列を取得
    	xReturnValue = cfGetTenpoSVR(aglngKigyoCd, Session("LogonID"),apstrKijunbi, 0, agvalTblCnt, agvalTblData, True)
	End Select
	Select Case xReturnValue
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(kensaku.asp):店舗一覧取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			agintError = 1
			Exit Function
	End Select
	
	
	
	'選択無し対応のため、全店舗分の店舗ｺｰﾄﾞも変数にもっておく
	agstrTenpoData = ""
	for apintidx = 0 to ubound(agvalTblData,2)
		if apintidx = 0 then
			agstrTenpoData = agvalTblData(0,apintidx)
		else
			agstrTenpoData = agstrTenpoData & "," & agvalTblData(0,apintidx)
		end if
	next
	
	afGetTenpo = true
	
End function
%>

<%
Function afGetKinKbn()
'************************************************************************
'*  関数名　　: Function afGetKinKbn() 
'*  版数　　　: 001
'*  機能概要　: 金額表示区分の表示フラグを取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/08/24 Ver 001 新規作成　by 樋野
'************************************************************************
	Dim xSql
	Dim xstrTemp

	afGetKinKbn = False

	aglngKHKbnFlg = 0
	
	'SQL文作成
	xSql = ""
	xSql = xSql & "SELECT 店舗CD"
	xSql = xSql & ",FC区分 "
	xSql = xSql & "  FROM M_店舗"
	xSql = xSql & " WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & "   AND FC区分 = 1"
	'SQL実行
	Select Case cfGetSearchData(xSql, xstrTemp, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetKinKbn(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gfr020")
			agintError = 99
			Exit Function
		Case SQL_DATA_NONE
			aglngKHKbnFlg = 0
		Case SQL_SUCCESS
			aglngKHKbnFlg = 1
	End Select
	
	'正常終了
	afGetKinKbn = True

End Function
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
'*  更新履歴　: 2001/01/17 Ver 001 版数を001とする  by 大谷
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
