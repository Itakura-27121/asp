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
'*  ファイル名　　: list.asp
'*  版数　　　　　: 001
'*  機能概要　　　: 検索部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*  更新履歴　　　: 2011/06/15 Rev 11.6.15 店舗ログイン・更新時にJSエラーが発生するバグ修正 by M.Iiduka
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
-->
</script>
</head>

<%
    '変数宣言
    Dim aglngKigyoCd			        '所属企業コード
    Dim aglngTenpoCd			        '所属店舗コード
    Dim agstrTenpoNm			        '所属店舗名
    Dim agintTenpoKbn			        '店舗区分【0：店舗 1：本部】

    Dim agstrSelSyukkobi                '選択出庫日
    Dim aglngSelTenpoCd                 '選択店舗CD
    Dim agstrSelTenpoNm                 '選択店舗名称
    Dim aglngSelBumonCd                 '選択部門CD
    Dim agstrSelBumonNm                 '選択部門名称
    
	Dim agstrSessionID                  'セッションID   
	Dim agstrSysDate                    'システム日付

    Dim agstrProcID                     'プログラムID

    Dim agstrTenpoDataTbl()		        '店舗名保存配列
    Dim agintTenpoDataCnt		        '店舗名保存配列・件数
    Dim agstrBumonDataTbl()             '部門名保存配列
    Dim agintBumonDataCnt               '部門名保存配列・件数
    Dim agstrHattyuuBunruiDataTbl()     '発注分類保存配列
    Dim agintHattyuuBunruiDataCnt       '発注分類保存配列・件数
    Dim agstrDaiBunruiDataTbl()         '大分類保存配列
    Dim agintDaiBunruiDataCnt           '大分類保存配列・件数
    Dim agstrTyuuBunruiDataTbl()        '中分類保存配列
    Dim agintTyuuBunruiDataCnt          '中分類保存配列・件数

    Dim agstrSelSyukkobi_D              '選択出庫日（初期表示用）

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
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

	aglngKigyoCd = Session("wk_ComCD")		    '企業CD
	aglngTenpoCd = Session("wk_BrcCD")		    '店舗CD
    agstrTenpoNm = Session("wk_BrcName")        '店舗名

    agstrProcID = Request("hidProcID")          'プログラムID
    agstrSelSyukkobi = Request("hidSyukkobi")   '選択出庫日
    aglngSelTenpoCd = Request("hidTenpoCd")     '選択店舗CD
    agstrSelTenpoNm = Request("hidTenpoNm")     '選択店舗名称
    
	if Request("hidBumonCd") = "0" then
		aglngSelBumonCd = "NOSELECT"
	else
		aglngSelBumonCd = Request("hidBumonCd")     '選択部門CD
	end if
    agstrSelBumonNm = Request("hidBumonNm")     '選択部門名称
    
	agstrSessionID	= session.SessionID         'セッションID   
	agstrSysDate = left(cfSetDatetime(),10)     'システム日付

	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub

	'本部の場合のみ店舗マスタの情報取得
	if (agintTenpoKbn = "1") and (aglngSelTenpoCd = "" or agstrProcID = "GGF090_SHINKI") then
	    if afGetTenpo() = false then exit sub
	else
	    Redim agstrTenpoDataTbl(1,0)		'店舗名保存配列
	    if aglngSelTenpoCd = "" then    
	        agstrTenpoDataTbl(0,0) = aglngTenpoCd
	        agstrTenpoDataTbl(1,0) = agstrTenpoNm
	    else    
	        agstrTenpoDataTbl(0,0) = aglngSelTenpoCd
	        agstrTenpoDataTbl(1,0) = agstrSelTenpoNm
        end if
        agintTenpoDataCnt = 1		        '店舗名保存配列・件数
	end if
	
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub
	
	'発注分類マスタの情報取得
    if afGetHattyuuBunrui() = false then exit sub

	'大分類マスタの情報取得
    if afGetDaiBunrui() = false then exit sub

	'中分類マスタの情報取得
    if afGetTyuuBunrui() = false then exit sub
	
	'在庫コントロールの存在チェック
	if afChkZaikoControl() = false then exit sub
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
%>
	<!--HTML本文開始-->
	<body onload="frmSearch.radKensakuJyouken[0].focus();
	afSetBumon(<%=agintTenpoKbn%>,'<%=aglngSelBumonCd%>');
<% if agintHattyuuBunruiDataCnt <> 0 then %>
	<%if agstrProcID = "GGF090_SHINKI" and agintTenpoKbn = "1" then%>
    csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null
    ,false,false,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
    <%else%>
    csChgSecondListValue(frmSearch.selHattyuuBunrui,0,null
    ,false,false,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
    <%end if%>
<% end if %>	
<% if agintDaiBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selTyuuBunrui,'0'
    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
<% end if %>
    ">
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="420px" border="1" cellspacing="1" cellpadding="2" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
		<!--検索条件-->
		<tr>
		    <td nowrap width="80px" rowspan="2" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">検索条件</font></td>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
				<input type="radio" name="radKensakuJyouken" value="0" checked onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">コード順
				<input type="radio" name="radKensakuJyouken" value="1" onclick="frmSearch.radKensakuJyouken.value=this.value;afChgKensakuJyouken();">分類順</td>				
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" width="80px">
				<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
					name="btnReset" onclick="reset();afSetDefault();"></td></tr>
		<tr>
			<td nowrap width="230px" height="20px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<input type="radio" name="radKensakuJyouken2" value="0" onclick="frmSearch.radKensakuJyouken2.value=this.value;">未入力
				<input type="radio" name="radKensakuJyouken2" value="1" onclick="frmSearch.radKensakuJyouken2.value=this.value;">入力済
				<input type="radio" name="radKensakuJyouken2" value="2" checked onclick="frmSearch.radKensakuJyouken2.value=this.value;">全て</td></tr>
		<!--出庫日-->
	    <tr height="25px">
		    <td nowrap width="80px" bgcolor="<% = GG_TABLE_TITLE %>">
		    	<font color="white">出庫日</font></td>
		    <td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
<% if agstrSelSyukkobi <> "" and agstrProcID <> "GGF090_SHINKI" then %>
            <%=Format(agstrSelSyukkobi,"yyyy年mm月dd日") & "(" & Format(agstrSelSyukkobi,"aaa") & ")"%>
                <input type="hidden" name="selYear" value="<%=DatePart("yyyy",agstrSelSyukkobi)%>">    
                <input type="hidden" name="selMonth" value="<%=RIGHT("0" & DatePart("m",agstrSelSyukkobi),2)%>">    
                <input type="hidden" name="selDay" value="<%=RIGHT("0" & DatePart("d",agstrSelSyukkobi),2)%>">    
<% else %>
<%		if agstrProcID = "GGF090_SHINKI" then
			agstrSelSyukkobi_D = agstrSelSyukkobi
   	    else
   			agstrSelSyukkobi_D = left(cfSetDatetime(),10)
   	    end if%>        
<%		call afCrtHtml_InputDate("selYear","selMonth","selDay","lblYoubi","afGetYoubi()",agstrSelSyukkobi_D)%></td></tr>
<% end if %>
	    <!--店舗データ-->
		<tr height="25px"> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗名</font></td> 
			<td width="150px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
<% if aglngSelTenpoCd <> ""  and agstrProcID <> "GGF090_SHINKI" then %>
            <%=agstrSelTenpoNm%>
                <input type="hidden" name="selTenpo" value="<%=aglngSelTenpoCd%>">    
<% else %>            
    <% if agintTenpoKbn = "1" then %>	    
	    		<select name="selTenpo" style="WIDTH:150px" size="1" onchange="
	    		 afSetBumon(<%=agintTenpoKbn%>,'');
	<%		if agintHattyuuBunruiDataCnt <> 0 then %>
    				 csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null
    				 ,false,false,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
    <%		end if %>
    		">
    <%		if agstrProcID = "GGF090_SHINKI" and aglngSelTenpoCd <> "NOSELECT" then%>
	<%			call csMakeList(agstrTenpoDataTbl,0,1,aglngSelTenpoCd,false,agintTenpoDataCnt) %>
	<%		else%>
	<%			call csMakeList(agstrTenpoDataTbl,0,1,null,false,agintTenpoDataCnt) %>
	<%		end if%>
    		</select>
    <% else %>
            <%=agstrTenpoNm%>
            <input type="hidden" name="selTenpo" value="<%=aglngTenpoCd%>">    
    <% end if %>
<% end if %>
            </td>    
        <!--部門名-->
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門名</font></td>
			<td width="150px" nowrap bgcolor="<% = GG_TABLE_FIELD %>">
<% if aglngSelBumonCd <> "" and agstrProcID <> "GGF090_SHINKI" then %>
            <%=agstrSelBumonNm%>
                <input type="hidden" name="selBumon" value="<%=aglngSelBumonCd%>">    
<% else %>            
				<select name="selBumon" style="WIDTH:100%" size="1">
				</select>
<% end if %>
            </td></tr>
        <!--発注分類-->
		<tr> 
			<td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">発注分類</font></td> 
			<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="3">
				<select name="selHattyuuBunrui" style="WIDTH:150px" size="1">
<% if agintHattyuuBunruiDataCnt = 0 then %>
                    <option value="NOSELECT">未設定</option>
<% end if %>
				</select></td></tr>
        <tr>
        <!--食材大分類-->
		    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材大分類</font></td>
		    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selDaiBunrui" style="WIDTH:150px" size="1" disabled onchange="csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);">
<% call csMakeList(agstrDaibunruiDataTbl,0,1,"NOSELECT",true,agintDaibunruiDataCnt) %>
		        </select></td>
        <!--食材中分類-->
		    <td width="80px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">食材中分類</font></td>
		    <td nowrap valign="top" bgcolor="<% = GG_TABLE_FIELD %>">
		        <select name="selTyuuBunrui" style="WIDTH:150px" size="1" disabled>
<% if agintDaiBunruiDataCnt = 0 then %>
                    <option value="NOSELECT">選択なし</option>
<% end if %>
		        </select></td></tr>
	</table>	

	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">
	<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">
    <input type="hidden" name="hidSysDate" value="<%= Format(now,"yyyy/mm/dd")%>">
	<input type="hidden" name="hidRcdNumber" value="0">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">				
	</form>
	</body>
	</html>
<%
End Sub

function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpoKbn = false
	
	'店舗マスタからデータ取得
	apstrSQL = "SELECT M_店舗.店舗区分"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE M_店舗.企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND	M_店舗.店舗CD = " & aglngTenpoCd
			 
	select case cfGetSearchData(apstrSQL,agintTenpoKbn,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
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
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetTenpo = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,店舗名称 "
	apstrSQL = apstrSQL & " FROM M_店舗 "
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD"

	select case cfMkArraySearchData(apstrSQL,agintTenpoDataCnt,agstrTenpoDataTbl,True)
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(0)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	case SQL_SUCCESS

	end select
	
	afGetTenpo = true
End function

function afGetBumon()
'************************************************************************
'*  関数名　　: function afGetBumon() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の部門データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetBumon = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 店舗CD,部門CD,部門名称"
	apstrSQL = apstrSQL & " FROM M_部門"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " UNION SELECT 店舗CD,0 AS 部門CD,'未設定' AS 部門名称"
	apstrSQL = apstrSQL & " FROM M_店舗"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " ORDER BY 店舗CD,部門CD"

	select case cfMkArraySearchData(apstrSQL,agintBumonDataCnt,agstrBumonDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select

    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valBumon"								        '部門リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtBumon"									        '部門リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntBumon"								        '部門リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrBumonDataTbl,cgintSecond)					        '配列セット(部門)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue
	
	afGetBumon = true

End function

function afGetHattyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetHattyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の発注分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrTempTbl()          'データ取得用テンポラリ
    Dim aplngIdx                'ループカウンタ

	afGetHattyuuBunrui = false
	
	if cstr(agintTenpoKbn) = "1" then
	'本部
		apstrSQL = "SELECT 店舗CD,発注分類CD,発注分類名称,0 FROM M_発注分類"
		apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,1"
		apstrSQL = apstrSQL & " FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD = M_店舗.企業CD"
		apstrSQL = apstrSQL & " AND M_業態発注分類.業態CD=M_店舗.業態CD"
		apstrSQL = apstrSQL & " WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT 店舗CD,0 as 発注分類CD,'未設定' as 発注分類名称,-1"
		apstrSQL = apstrSQL & " FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " ORDER BY 1,4,2"
	else
	'店舗
		apstrSQL = "SELECT 店舗CD,発注分類CD,発注分類名称,0 FROM M_発注分類"
		apstrSQL = apstrSQL & " WHERE 企業CD=" & aglngKigyoCd & " AND 店舗CD=" & aglngTenpoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT M_店舗.店舗CD,M_業態発注分類.発注分類CD,M_業態発注分類.発注分類名称,1"
		apstrSQL = apstrSQL & " FROM M_業態発注分類 RIGHT JOIN M_店舗 ON M_業態発注分類.企業CD=M_店舗.企業CD"
		apstrSQL = apstrSQL & " AND M_業態発注分類.業態CD=M_店舗.業態CD"
		apstrSQL = apstrSQL & " WHERE M_業態発注分類.企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " AND M_店舗.店舗CD=" & aglngTenpoCd
		apstrSQL = apstrSQL & " UNION ALL"
		apstrSQL = apstrSQL & " SELECT 店舗CD,0 as 発注分類CD,'未設定' as 発注分類名称,-1"
		apstrSQL = apstrSQL & " FROM M_店舗 WHERE 企業CD=" & aglngKigyoCd
		apstrSQL = apstrSQL & " AND 店舗CD=" & aglngTenpoCd
		apstrSQL = apstrSQL & " ORDER BY 1,4,2"
	end if
	
	select case cfMkArraySearchData(apstrSQL,agintHattyuuBunruiDataCnt,apstrTempTbl,True)
	case SQL_SUCCESS
		ReDim agstrHattyuuBunruiDataTbl(2,Ubound(apstrTempTbl,2))
		for aplngIdx=0 to ubound(apstrTempTbl,2)
			if cint(apstrTempTbl(3,aplngIdx)) = 1 then
			'業態発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = "G" & apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = "(業態)" & apstrTempTbl(2,aplngIdx)
			else
			'発注分類
				agstrHattyuuBunruiDataTbl(0,aplngIdx) = apstrTempTbl(0,aplngIdx)
				agstrHattyuuBunruiDataTbl(1,aplngIdx) = apstrTempTbl(1,aplngIdx)
				agstrHattyuuBunruiDataTbl(2,aplngIdx) = apstrTempTbl(2,aplngIdx)
			end if
		next
	case SQL_DATA_NONE
	    afGetHattyuuBunrui = true
	    exit function
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
    '親子ドロップダウンリスト用配列作成
	cgstrSecondValueNm	= "valHattyuuBunrui"								'発注分類リストボックスVALUE JAVA格納配列名
	cgstrSecondTextNm = "txtHattyuuBunrui"									'発注分類リストボックスTEXT JAVA格納配列名
	cgstrSecondCountNm	= "cntHattyuuBunrui"								'発注分類リスト組織上位毎カウント JAVA格納配列名
	call csMoveArray(agstrTenpoDataTbl,cgintFirst)					        '配列セット(店舗)
	call csMoveArray(agstrHattyuuBunruiDataTbl,cgintSecond)					'配列セット(発注分類)
	call csMakeSecondArray(SQL_SUCCESS,agintTenpoDataCnt,0,0,1,2)	        'Java配列セット
	call csChgSecondListValue

	afGetHattyuuBunrui = true
	
End function

function afGetDaiBunrui()
'************************************************************************
'*  関数名　　: function afGetDaiBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の大分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetDaiBunrui = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 大分類CD,大分類名称"
	apstrSQL = apstrSQL & " FROM M_大分類"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -S-
'	apstrSQL = apstrSQL & " UNION SELECT 0 AS 大分類CD,'未設定' AS 大分類名称"
'	apstrSQL = apstrSQL & " FROM M_企業"
'	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -E-
	apstrSQL = apstrSQL & " ORDER BY 大分類CD"

	select case cfMkArraySearchData(apstrSQL,agintDaiBunruiDataCnt,agstrDaiBunruiDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	case SQL_NG
	'エラー
		call asErrorHTML(99)
		exit function
	end select
	
	afGetDaiBunrui = true
	
End function

function afGetTyuuBunrui()
'************************************************************************
'*  関数名　　: function afGetTyuuBunrui() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の中分類データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/07 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2002/04/17 Ver 002 中分類がなくてもOK  by みやぎ
'************************************************************************
    Dim apstrSQL				'SQL文
	Dim apstrKekka
	
	afGetTyuuBunrui = false
	
	if agintDaiBunruiDataCnt <> 0 then
	    '企業仕入先マスタからデータ取得
	    apstrSQL = "SELECT 大分類CD,中分類CD,中分類名称"
	    apstrSQL = apstrSQL & " FROM M_中分類"
	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -S-
'	    apstrSQL = apstrSQL & " UNION SELECT 大分類CD,0 AS 中分類CD,'未設定' AS 中分類名称"
'	    apstrSQL = apstrSQL & " FROM M_大分類"
'	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'	    apstrSQL = apstrSQL & " UNION SELECT 0 AS 大分類CD,0 AS 中分類CD,'未設定' AS 中分類名称"
'	    apstrSQL = apstrSQL & " FROM M_企業"
'	    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
'DEL 02/03/18 TASHIRO 食材分類から"未設定"を外す -E-
	    apstrSQL = apstrSQL & " ORDER BY 大分類CD,中分類CD"

	    select case cfMkArraySearchData(apstrSQL,agintTyuuBunruiDataCnt,agstrTyuuBunruiDataTbl,True)
	    case SQL_SUCCESS
			apstrKekka = SQL_SUCCESS
	    case SQL_DATA_NONE
			apstrKekka = SQL_DATA_NONE
	    case SQL_NG
	    'エラー
	    	call asErrorHTML(99)
	    	exit function
	    end select
	
        '親子ドロップダウンリスト用配列作成
	    cgstrSecondValueNm	= "valTyuuBunrui"								        '中分類リストボックスVALUE JAVA格納配列名
	    cgstrSecondTextNm = "txtTyuuBunrui"									        '中分類リストボックスTEXT JAVA格納配列名
	    cgstrSecondCountNm	= "cntTyuuBunrui"								        '中分類リスト組織上位毎カウント JAVA格納配列名
	    call csMoveArray(agstrDaiBunruiDataTbl,cgintFirst)					        '配列セット(大分類)
	    call csMoveArray(agstrTyuuBunruiDataTbl,cgintSecond)					    '配列セット(中分類)
	    call csMakeSecondArray(apstrKekka,agintDaiBunruiDataCnt,0,0,1,2)	        'Java配列セット
	    call csChgSecondListValue
    end if
    
	afGetTyuuBunrui = true
	
End function

function afChkZaikoControl()
'************************************************************************
'*  関数名　　: function afChkZaikoControl() 
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/01/18 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrSQL				'SQL文
    Dim apstrWork               'ワーク

    afChkZaikoControl = false
    
    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd
    
    select case cfGetSearchData(apstrSQL,apstrWork,true)
    case SQL_SUCCESS
	case SQL_DATA_NONE
		call asErrorHTML(3)
		exit function
	case SQL_NG
		call asErrorHTML(99)
		exit function
    end select
    
    afChkZaikoControl = true
    
end function        

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi,Byval apstrDefalutDate)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngNow_Month      'システム日付(月)
    Dim aplngNow_Day        'システム日付(日)
    Dim aplngNow_Week       'システム日付(曜日)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    
    'システム日付の取得
    aplngNow = apstrDefalutDate
    aplngNow_Year = DatePart("yyyy",aplngNow) 
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(apstrDefalutDate,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = DatePart("yyyy",now) - ZAIKO_YEARRANGE to  DatePart("yyyy",now)
        if aplngIdx = aplngNow_Year then
		    Response.Write("    <option value=" & aplngIdx & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & aplngIdx & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>年" & vbCrLf)
    '月
    Response.Write("<select name='" & apstrMounth & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 12
        if aplngIdx = aplngNow_Month then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>月" & vbCrLf)
    '日
    Response.Write("<select name='" & apstrDate & "' size='1' style='HEIGHT: 20px; WIDTH: 40px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf)
    for aplngIdx = 1 to 31
        if aplngIdx = aplngNow_Day then
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & " selected>" & aplngIdx & "</option>" & vbCrLf)
        else
		    Response.Write("    <option value=" & Right("00" & aplngIdx,2) & ">" & aplngIdx & "</option>" & vbCrLf)
        end if
    next
    Response.Write("</select>日" & vbCrLf)
    '曜日
    Response.Write("<font id='" & apstrYoubi & "'>" & aplngNow_Week & "</font>" & vbCrLf)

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
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2011/06/15 Rev 11.6.15 店舗ログイン・更新時にJSエラーが発生するバグ修正 by M.Iiduka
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
    if (afErrorChk() == false){return;}
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
<% if agstrSelSyukkobi = "" or agstrProcID = "GGF090_SHINKI" then %>
    afGetYoubi();
	afSetBumon(<%=agintTenpoKbn%>,"<%=aglngSelBumonCd%>");	
<% end if %>
<% if agintHattyuuBunruiDataCnt <> 0 then %>
	<%if agstrProcID = "GGF090_SHINKI" and agintTenpoKbn = "1"  then%>
	csChgSecondListValue(frmSearch.selHattyuuBunrui,frmSearch.selTenpo.selectedIndex,null
	,false,false,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	<%else%>
	csChgSecondListValue(frmSearch.selHattyuuBunrui,0,null
	,false,false,valHattyuuBunrui,txtHattyuuBunrui,cntHattyuuBunrui);
	<%end if%>
<% end if %>
frmSearch.selHattyuuBunrui.value='0';
if(frmSearch.selBumon.value=='NOSELECT'){
	frmSearch.selBumon.value='0';
}

<% if agintDaiBunruiDataCnt <> 0 then %>
	csChgSecondListValue(frmSearch.selTyuuBunrui,'0'
    ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
<% end if %>
}

//検索条件変更時
function afChgKensakuJyouken()
{
    //大分類と中分類の表示・非表示を切り替える
    if (frmSearch.radKensakuJyouken[0].checked == true) {
        frmSearch.selDaiBunrui.disabled = true;
        frmSearch.selTyuuBunrui.disabled = true;
        frmSearch.selDaiBunrui.value = "NOSELECT";
        csChgSecondListValue(frmSearch.selTyuuBunrui,frmSearch.selDaiBunrui.selectedIndex
            ,null,true,true,valTyuuBunrui,txtTyuuBunrui,cntTyuuBunrui);
    }else{
        frmSearch.selDaiBunrui.disabled = false;
        frmSearch.selTyuuBunrui.disabled = false;
    }
}
//出庫日の曜日取得
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.selYear", _
					"document.frmSearch.selMonth", _
					"document.frmSearch.selDay","lblYoubi" %>
	return true;
}

//検索実行
function afErrorChk()
{
<% if agstrSelSyukkobi = "" then %>
    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value

    //編集中の場合、編集内容を破棄するか確認
    if (parent.fraCommand.frmMenu.hidCommandPhase.value == "1"){
        if (confirm("変更された内容が無効になります。よろしいですか？")==false){
            return false;
        }
    }

	//出庫日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}

    apstrDate = apstrDate + "/" + frmSearch.selDay.value;
    
    //未来日付は指定できない
    if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
        alert("未来日付は指定できません");
        frmSearch.selYear.focus();
        return false;
    }

<% end if %>
	return true;
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}

//部門のListBoxｾｯﾄ	02/04/17 miyagi 部門が未設定で来た時の条件修正
function afSetBumon(apintFlg,aplngBumonCd_d)
{
	if (apintFlg==1){
		if (aplngBumonCd_d == "" || aplngBumonCd_d == "NOSELECT"){
			<%if agstrProcID = "GGF090_SHINKI" then%>
				csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
			<%else%>
				document.frmSearch.selBumon.value=0
			<%end if%>
		}else{
			//document.frmSearch.selBumon.value=aplngBumonCd_d
			<% if agstrProcID = "GGF090_SHINKI" then %>
				csChgSecondListValue(frmSearch.selBumon,frmSearch.selTenpo.selectedIndex,aplngBumonCd_d,false,false,valBumon,txtBumon,cntBumon);
			<%else%>
				document.frmSearch.selBumon.value=aplngBumonCd_d
			<%end if%>
		}
	}else{
		if (aplngBumonCd_d == "" || aplngBumonCd_d == "NOSELECT"){
			<%if agstrProcID = "GGF090_SHINKI" then%>
				csChgSecondListValue(frmSearch.selBumon,0,null,false,false,valBumon,txtBumon,cntBumon);
			<%else%>
				document.frmSearch.selBumon.value=0
			<%end if%>
		}else{
			<% if agstrProcID = "GGF090_SHINKI" then %>
				csChgSecondListValue(frmSearch.selBumon,0,aplngBumonCd_d,false,false,valBumon,txtBumon,cntBumon);
			<%else%>
				document.frmSearch.selBumon.value=aplngBumonCd_d
			<%end if%>
		}
	}

	return true;
}
-->
</script>