<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : list.asp
'*  版数　　　　　: 002
'*  機能概要　　　: 検索画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*            　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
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
    Dim apstrKijunbi            '基準日
    
    Dim agintTenpoKbn			'店舗区分【0：店舗 1：本部】
    
    Dim agstrKessanTsuki        '決算月
    Dim agstrKessanbi           '決算日
    Dim agintNendoFlg           '年度フラグ
    Dim agintGetsudoFlg         '月度フラグ
    Dim aglngNendo              '年度

    Dim apstrKigyoDataTbl()		'企業名保存配列
    Dim aglngKigyoDataCnt	    '企業名保存配列・件数
    Dim agstrTenpoDataTbl()		'店舗名保存配列
    Dim agintTenpoDataCnt		'店舗名保存配列・件数
	Dim apstrTenpoResult		'店舗名保存配列検索結果フラグ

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
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*        　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	'基準日取得
	Select Case cfGetKijunbi(Session("wk_ComCD"), apstrKijunbi, True)
		Case SQL_NG, SQL_DATA_NONE
			Call csOutputLogTxt(err.number, "asMain(list.asp):基準日取得エラー(" & err.Description & ")", "Error",Session("PROCID"))
			Exit Sub
	End Select
	
    Select Case Right(Session("PROCID"),1)
    Case 1,2
    'FCジー機能、FCザー機能
	    '企業マスタの取得
	    If Not(afGetKigyo) Then
	    	Exit Sub
	    End If
    End Select

    '店舗マスタの取得
    If Not(afGetTenpo) Then
	    Exit Sub
    End If
	
	'HTML作成
	call asMakeHTML
	
End Sub

function afGetKigyo()
'************************************************************************
'*  関数名　　: afGetKigyo() 
'*  機能概要　: 検索条件の企業データ取得
'*  引数　　　: 無し
'*  戻り値　　: True : 成功  False : 失敗
'*  備考　　  : 
'*  更新履歴　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
'	Dim xSql 
	Dim xRtn
			
	afGetKigyo = false	'戻値初期化

    Select Case Right(Session("PROCID"),1)
    Case 1
    'FCジー機能
        'ザー企業配列を取得 ※ジー機能(PGIDの末尾が"1")で使用
        xRtn = cfGetKigyoR(Session("wk_ComCD"), apstrKijunbi, 0, aglngKigyoDataCnt, apstrKigyoDataTbl, true)
    Case 2
    'FCザー機能
        'ジー企業配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
        xRtn = cfGetKigyoE(Session("wk_ComCD"), apstrKijunbi, 0, aglngKigyoDataCnt, apstrKigyoDataTbl, true)
	End Select

	select case xRtn
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asErrorHTML(3)
		exit function
	case SQL_NG
	'Dbエラー時処理
		call csOutputLogTxt(err.number, "afGetKigyo(list.asp):" & err.Description, "Error",Session("PROCID"))
		call asErrorHTML(SQL_NG)
		exit function
	case SQL_SUCCESS
		if aglngKigyoDataCnt<2 then
		    call asErrorHTML(3)
			exit function
		end if	
	end select
		
	afGetKigyo = true	'戻値セット
	
end function

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*          　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
	cgstrSecondValueNm	= "valTenpo"									'リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtTenpo"										'リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntTenpo"									'リスト店舗毎カウント JAVA格納配列名
	call csMoveArray(apstrKigyoDataTbl,cgintFirst)						'配列セット(企業)
	call csMoveArray(agstrTenpoDataTbl,cgintSecond)						'配列セット(店舗)
	Select Case Right(Session("PROCID"),1)
	Case 1
		call csMakeSecondArray(apstrTenpoResult,aglngKigyoDataCnt,0,0,1,2)	'Java配列セット
	Case 2
		call csMakeSecondArray(apstrTenpoResult,aglngKigyoDataCnt,2,3,1,2)	'Java配列セット
	End Select

	call csChgSecondListValue

%>
	<!--HTML本文開始-->
<%	Select Case Right(Session("PROCID"),1)
	Case 1,2%>
		<body onload="csChgSecondListValue(frmSearch.selTenpo,0,null,false,true,valTenpo,txtTenpo,cntTenpo);frmSearch.selYear.focus();">
<%	Case Else%>
		<body onload="frmSearch.selYear.focus();">
<%	End Select%>
	<form action="crw.asp" method="post" name="frmSearch" target="fraPreview" onsubmit="return false">
	
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr><td>

	<table width="320px" border="1" cellspacing="1" cellpadding="2" align="center"
		bordercolor="<% = GF_TABLE_BORDERCOLOR %>" 
		bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" 
		bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
		<!--対象年度-->
	    <tr>
		    <td nowrap width="60px" bgcolor="<% = GF_TABLE_TITLE %>">
		    	<font color="white">対象年度</font></td>
		    <td nowrap width="230px" bgcolor="<% = GF_TABLE_FIELD %>">
			<% call afCrtHtml_InputDate("selYear")%>
            </td>
        </tr>

<%		Select Case Right(Session("PROCID"),1)
		Case 1,2%>
		<!--企業名-->
		<tr>
			<td nowrap bgcolor="<% = GF_TABLE_TITLE %>">
<%			Select Case Right(Session("PROCID"),1)
			Case 1%>
				<font color="white">企業名(R)</font></td>
<%			Case 2%>
				<font color="white">企業名(E)</font></td>
<%			End Select%>
			<td nowrap bgcolor="<% = GF_TABLE_FIELD %>" colspan="2">
				<select size="1" id="KigyoCdList" name="selKigyoList" style="WIDTH:100%" align="left" onchange="csChgSecondListValue(frmSearch.selTenpo,this.selectedIndex,null,false,true,valTenpo,txtTenpo,cntTenpo);hidKigyoCd.value=selKigyoList.value">
				<%
				call csMakeList(apstrKigyoDataTbl,0,1,null,false,aglngKigyoDataCnt)
				%>	
				</select>
			</td>
		</tr>
<%		End Select%>
        
		<!--店舗名-->
<%		If Not((Right(Session("PROCID"),1) = 0) and (agintTenpoKbn = "0")) Then	
		'店舗ログイン以外%>
		<tr> 
			<td width="60px" nowrap bgcolor=<% = GF_TABLE_TITLE %>><font color=white>店舗名</font></td> 
			<td nowrap bgcolor=<% = GF_TABLE_FIELD %>>
				<select name="selTenpo" style="WIDTH:230px" multiple size="5">
<%				call csMakeList(agstrTenpoDataTbl,0,1,"NOSELECT",true,agintTenpoDataCnt)%>
				</select>
			</td>
		</tr>
<%		Else%>
			<input type="hidden" name="selTenpo" value=<%=Session("wk_BrcCD")%>>			
<%		End If%>

	<input type="hidden" name="hidKigyoCd" value="<% = Session("wk_ComCD") %>">
	<input type="hidden" name="hidTenpoKbn" value="<% = Session("wk_BrcCD") %>">
    <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	</table>	

    </td>
    </tr>
    </table>
	</form>
	</body>
	</html>
<%
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分 " _
			 & "FROM M_店舗 " _
			 & "WHERE M_店舗.企業CD = " & Session("wk_ComCD") & " " _
			 & "AND	  M_店舗.店舗CD = " & Session("wk_BrcCD") & ""
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	end select
	
	afGetTenpoKbn = true
	
End function

function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************

	afGetTenpo = false
	
	'店舗配列取得
	Select Case Right(Session("PROCID"),1)
	Case 0
	'標準機能
	    '店舗区分取得
	    If Not (afGetTenpoKbn()) Then
	    	Exit Function
	    End if
	
	    '本部の場合、店舗配列を取得
	    If agintTenpoKbn = "1" Then
            '店舗配列を取得 ※通常機能(PGIDの末尾が"0")で使用
    	    apstrTenpoResult = cfGetTenpo(Session("wk_ComCD"), apstrKijunbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
    	Else
    	    apstrTenpoResult = SQL_SUCCESS
	    End If
	Case 1
	'FCジー機能
	    'ザー店舗配列を取得 ※ジー機能(PGIDの末尾が"1")で使用
	    apstrTenpoResult = cfGetTenpoR(Session("wk_ComCD"), apstrKijunbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
	Case 2
	'FCザー機能
	    'ジー店舗配列を取得 ※ザー機能(PGIDの末尾が"2")で使用
	    apstrTenpoResult = cfGetTenpoE(Session("wk_ComCD"), apstrKijunbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
	Case 3
	'SVR機能
	    '担当店舗配列を取得 ※SVR機能(PGIDの末尾が"3")で使用
    	apstrTenpoResult = cfGetTenpoSVR(Session("wk_ComCD"), Session("LogonID"),apstrKijunbi, 0, agintTenpoDataCnt, agstrTenpoDataTbl, True)
	End Select
	
	Select Case apstrTenpoResult
		Case SQL_NG
			Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):店舗一覧取得ｴﾗｰ(" & err.Description & ")", "Error",Session("PROCID"))
			Call asErrorHTML(99)
			Exit Function
		Case SQL_DATA_NONE, SQL_DATA_DEL
			Call asErrorHTML(1)
			Exit Function
	End Select

	afGetTenpo = true
	
End function

function afGetNendo()
'************************************************************************
'*  関数名　　: function afGetNendo() 
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ
    Dim apstrGetsudo            '月度
       
    afGetNendo = false
    
	'店舗マスタからデータ取得
	apstrSQL = "SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ"
	apstrSQL = apstrSQL & " FROM M_企業"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & Session("wk_ComCD")
			 
	select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(2)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	agstrKessanTsuki = Right("00" & apstrTempDataTbl(0,0),2)    '決算月
	agstrKessanbi = Right("00" & apstrTempDataTbl(1,0),2)       '決算日
	agintNendoFlg = apstrTempDataTbl(2,0)                       '年度ﾌﾗｸﾞ
	agintGetsudoFlg = apstrTempDataTbl(3,0)                     '月度ﾌﾗｸﾞ
	
	'月度を取得
    Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
	
	'年度を取得
    aglngNendo = cfGetTaisyoNendo(apstrGetsudo,agstrKessanTsuki,agstrKessanbi,agintNendoFlg,agintGetsudoFlg)
    
    afGetNendo = true
    
end function

function afCrtHtml_InputDate(ByVal apstrYear)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'*  　　　　　: 2010/05/18 Rev 10.5.18 FCジー・FCザー・SVR機能追加 by 田坂
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    Dim aplngNendo          'システム年度
    
	'決算日を取得
	if afGetNendo() = false then exit function

    'システム日付の取得
    aplngNow = now
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    
	'年:システム日付-4～システム日付で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - 4 to  aplngNow_Year
        if aplngIdx = aglngNendo then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年度" & vbCrLf)

	afCrtHtml_InputDate = apstrHtml

end function

Sub asErrorHTML(apintError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/15 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = apintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>

<script language="JavaScript">
<!--

//検索実行
function afSearch()
{
	parent.fraList.frmSearch.submit();
}
-->
</script>