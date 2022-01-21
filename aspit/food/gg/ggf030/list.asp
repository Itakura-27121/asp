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
'*  ファイル名　　: list.asp
'*  機能概要　　　: 検索部を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  更新履歴　　　: 2005/04/17 Ver 002 科目追加対応  by toho大森
'*  更新履歴　　　: 2005/10/05 Rev 5.10.11 客注対応 by 安倍
'*  更新履歴　　　: 2006/08/24 Rev 6.8.24 店舗内の別部門への振替が出来ない不具合に対応 by 安倍
'*                : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'*                : Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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

    Dim agstrShimeNengetsu              '在庫締年月
    Dim agstrKessanbi                   '決算日
    Dim agintGetsudoFlg                 '月度フラグ
    Dim agstrTaisyoubiFrom              '対象日(From)
    Dim agstrTaisyoubiTo                '対象日(To)

    Dim agstrFurikaebi                  '振替日
    Dim agstrNouhinbi                   '納品日
    Dim aglngShimeFlg                   '締フラグ
    Dim aglngSakiTenpoCd                '振替先店舗CD
    Dim agstrSakiTenpoNm                '振替先店舗名称
    Dim aglngSakiBumonCd                '振替先部門CD
    Dim agstrSakiBumonNm                '振替先部門名称
    Dim aglngMotoTenpoCd                '振替元店舗CD
    Dim agstrMotoTenpoNm                '振替元店舗名称
    Dim aglngMotoBumonCd                '振替元部門CD
    Dim agstrMotoBumonNm                '振替元部門名称
    Dim aglngFurikaeKbn                 '振替区分
    
	Dim agstrSessionID                  'セッションID   
	Dim agstrSysDate                    'システム日付

    Dim agstrProcID                     'プログラムID

    Dim agstrTenpoDataTbl()		        '店舗名保存配列
    Dim agintTenpoDataCnt		        '店舗名保存配列・件数
    Dim agstrBumonDataTbl()             '部門名保存配列
    Dim agintBumonDataCnt               '部門名保存配列・件数

	Dim agstrFurikae_D					'振替日の初期値
    Dim aglngSakiTenpoCd_D				'振替先店舗CDの初期値
    Dim aglngSakiBumonCd_D				'振替先部門CDの初期値
    Dim aglngMotoTenpoCd_D				'振替元店舗CDの初期値
    Dim aglngMotoBumonCd_D				'振替元部門CDの初期値

    Dim aglngKamokuCd					'科目CD
    Dim agstrKamokuNm					'科目名称
    Dim agstrKamokuDataTbl()            '科目名保存配列
    Dim agintKamokuDataCnt              '科目名保存配列・件数
	Dim aglngKanriNumber				'管理番号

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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************

	'セッションチェック
	if not cfSessionChk then exit sub

    '情報取得
    call asGetParams

	'店舗区分を取得
	if afGetTenpoKbn() = false then exit sub

	'店舗マスタの情報取得
	if afGetTenpo() = false then exit sub
		
	'部門マスタの情報取得
	if afGetBumon() = false then exit sub

	'科目マスタの情報取得
	if afGetKamoku() = false then exit sub

    '決算日の取得
    if afGetKessanbi() = false then exit sub
    
    '締年月の取得
    if afGetShimeNengatsu() = false then exit sub
    
    '対象範囲の取得
    Call afSetTaisyouHanni()
	
    'HTML作成
	call asMakeHTML
	
End Sub

Sub asGetParams()
'************************************************************************
'*  関数名　　: Sub asGetParams()
'*  版数　　　: 001
'*  機能概要　: パラメータ情報の取得
'*  引数　　　: 無し
'*  戻り値　　: 無し3
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2005/10/11 Rev 5.10.11 客注対応 by 安倍
'************************************************************************
	aglngKigyoCd = Session("wk_ComCD")		        '企業CD
	aglngTenpoCd = Session("wk_BrcCD")		        '店舗CD
    agstrTenpoNm = Session("wk_BrcName")            '店舗名
                                                    
	agstrSessionID	= Session.SessionID             'セッションID   
	agstrSysDate = left(cfSetDatetime(),10)         'システム日付

    agstrProcID = Request("hidProcID")              'プログラムID
    agstrFurikaebi = Request("hidFurikaebi")        '振替日
    agstrNouhinbi = Request("hidNouhinbi")          '納品日
    aglngShimeFlg = Request("hidShimeFlg")          '締フラグ
    aglngSakiTenpoCd = Request("hidSakiTenpoCd")    '振替先店舗CD
    agstrSakiTenpoNm = Request("hidSakiTenpoNm")    '振替先店舗名称
    aglngSakiBumonCd = Request("hidSakiBumonCd")    '振替先部門CD
    agstrSakiBumonNm = Request("hidSakiBumonNm")    '振替先部門名称
    aglngMotoTenpoCd = Request("hidMotoTenpoCd")    '振替元店舗CD
    agstrMotoTenpoNm = Request("hidMotoTenpoNm")    '振替元店舗名称
    aglngMotoBumonCd = Request("hidMotoBumonCd")    '振替元部門CD
    agstrMotoBumonNm = Request("hidMotoBumonNm")    '振替元部門名称
    aglngFurikaeKbn = Request("hidFuriKbn")         '振替区分

    aglngKamokuCd = Request("hidKamokuCd")			'科目CD
    agstrKamokuNm = Request("hidKamokuNm")			'科目名称

	aglngKanriNumber = cfSetZero(Request("hidKanriNumber"))	'管理番号
end sub

Sub asMakeHTML()
'************************************************************************
'*  関数名　　: Sub asMakeHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'************************************************************************
    
	if (agstrProcID = "GGF020_SHINKI") then
		if aglngSakiTenpoCd <> "NOSELECT" then
			aglngSakiTenpoCd_D = aglngSakiTenpoCd	'振替先店舗CDの初期値
		end if
		if aglngSakiBumonCd <> "NOSELECT" then
			aglngSakiBumonCd_D = aglngSakiBumonCd	'振替先部門CDの初期値
		end if
		if aglngMotoTenpoCd <> "NOSELECT" then
			aglngMotoTenpoCd_D = aglngMotoTenpoCd	'振替元店舗CDの初期値
		end if
		if aglngMotoBumonCd <> "NOSELECT" then
			aglngMotoBumonCd_D = aglngMotoBumonCd	'振替元部門CDの初期値
		end if
	end if

%>
	<!--HTML本文開始-->
	<body
<% if (agstrProcID = "GGF020") or (agstrProcID = "GGF010") then %>
	onload="parent.fraList.frmSearch.submit();"
<% elseif agstrProcID = "GGF010" AND aglngShimeFlg = "1" then %>
	onload="frmSearch.selYear.focus();afSetDefault();"
<% else %>
		onload="frmSearch.selYear.focus();
<%		if aglngSakiBumonCd_D <> "NOSELECT" and aglngSakiBumonCd_D <> "" then%>
			csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,<%=aglngSakiBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);
<%		else%>
			csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
<%		end if%>
<%		if aglngMotoBumonCd_D <> "NOSELECT" and aglngMotoBumonCd_D <> "" then%>
			csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,<%=aglngMotoBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);
<%		else%>
			csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
<%		end if%>
	"
<% end if %>
    >
    
    <form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
	
	<!--検索条件-->
	<table width="370px" border="1" cellspacing="1" cellpadding="2" valign="center" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
	<!--振替日-->
	<tr height="25px">
	    <td nowrap width="60px" bgcolor="<% = GG_TABLE_TITLE %>" colspan="2">
	    	<font color="white">振替日</font></td>
<% if agstrFurikaebi = "" OR (agstrProcID = "GGF020_SHINKI") then %>
<%		if agstrFurikaebi = "" then
			agstrFurikae_D = left(cfSetDatetime(),10)
		else
			agstrFurikae_D = agstrFurikaebi
		end if%>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<span id="spnFurikaebi">
<%		call afCrtHtml_InputDate("selYear","selMonth","selDay","lblYoubi","afGetYoubi()",agstrFurikae_D)%>
			</span>
<% else %>  
<%			agstrFurikae_D = agstrFurikaebi%>  
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
			<span id="spnFurikaebi">
            <%=Format(agstrFurikaebi,"yyyy年mm月dd日") & "(" & Format(agstrFurikaebi,"aaa") & ")"%>
                <input type="hidden" name="selYear" value="<%=DatePart("yyyy",agstrFurikaebi)%>">    
                <input type="hidden" name="selMonth" value="<%=RIGHT("0" & DatePart("m",agstrFurikaebi),2)%>">    
                <input type="hidden" name="selDay" value="<%=RIGHT("0" & DatePart("d",agstrFurikaebi),2)%>">    
            </span>
<% end if %>
        </td>
    </tr>

	<!--科目データ-->
	<tr height="25px">
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>" colspan="2">
			<font color="white">科目</font></td>
		<td nowrap width="230px" bgcolor="<% = GG_TABLE_FIELD %>">
<% if aglngKamokuCd = "" or (agstrProcID = "GGF020_SHINKI") then %>
			<select name="selKamoku" style="WIDTH:100%" size="1">
			<OPTION VALUE=0 selected>大分類設定科目</OPTION>
<%		call csMakeList(agstrKamokuDataTbl,0,1,aglngKamokuCd,false,agintKamokuDataCnt) %>
			</select>
<% else %>
        <% =agstrKamokuNm %>
            <input type="hidden" name="selKamoku" value="<% =aglngKamokuCd %>">
<% end if %>
		</td>
<% '' if agstrFurikaebi = "" OR (agstrProcID = "GGF010") OR (agstrProcID = "GGF020_SHINKI") then %>
<% if agstrFurikaebi = "" OR (agstrProcID = "GGF020_SHINKI") then %>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>">
		<span id="spnReset">
			<input type="button" value="入力リセット" style="HEIGHT:20x; WIDTH:80px" id="reset1" 
				name="btnReset" onclick="reset();afSetDefault();">
		</span></td>
<% else %>		    
		<span id="spnReset"></span></span>
<% end if %>
       </td></tr>

	<!--振替元店舗データ-->
	<tr height="25px">
		<td width="10px" nowrap bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2"><font color="white">振替元</font></td> 
		<td width="50px" nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
<% if aglngMotoTenpoCd = "" or (agstrProcID = "GGF020_SHINKI") then %>
<%		if aglngMotoBumonCd_D <> "NOSELECT" and aglngMotoBumonCd_D <> "" then%>
			<select name="selMotoTenpo" style="WIDTH:100%" size="1" onchange="
			 csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,<%=aglngMotoBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);">
<%		else%>
			<select name="selMotoTenpo" style="WIDTH:100%" size="1" onchange="
			 csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);">
<%		end if%>
<%		if aglngMotoTenpoCd_D <> "NOSELECT" and aglngMotoTenpoCd_D <> "" then%>
		    <% call csMakeList(agstrTenpoDataTbl,0,1,aglngMotoTenpoCd_D,false,agintTenpoDataCnt) %>
<%		else%>
			<% call csMakeList(agstrTenpoDataTbl,0,1,aglngTenpoCd,false,agintTenpoDataCnt) %>
<%		end if%>
			</select>
<% else %>
            <%=agstrMotoTenpoNm%><br>
            <input type="hidden" name="selMotoTenpo" value="<%=aglngMotoTenpoCd%>">
<% end if %>				
        </td></tr>  
	<tr height="25px">
	<!--振替元部門名-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
<% if aglngMotoBumonCd = "" or (agstrProcID = "GGF020_SHINKI") then%>
			<select name="selMotoBumon" style="WIDTH:100%" size="1">
			</select></td></tr>
<% else %>
            <%=agstrMotoBumonNm%><br>
            <input type="hidden" name="selMotoBumon" value="<%=aglngMotoBumonCd%>">
<% end if %>
	<!--振替先店舗データ-->
	<tr height="25px">
		<td width="10px" nowrap bgcolor="<% = GG_TABLE_TITLE %>" rowspan="2"><font color="white">振替先</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">店舗</font></td> 
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
<% if aglngSakiTenpoCd = "" or (agstrProcID = "GGF020_SHINKI") then%>
<%		if aglngSakiBumonCd_D <> "NOSELECT" and aglngSakiBumonCd_D <> "" then%>
			<select name="selSakiTenpo" style="WIDTH:100%" size="1" onchange="
			 csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,<%=aglngSakiBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);">
<%		else%>
			<select name="selSakiTenpo" style="WIDTH:100%" size="1" onchange="
			 csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);">
<%		end if%>
<%		if aglngSakiTenpoCd_D <> "NOSELECT" and aglngSakiTenpoCd_D <> "" then%>
		    <% call csMakeList(agstrTenpoDataTbl,0,1,aglngSakiTenpoCd_D,false,agintTenpoDataCnt) %>
<%		else%>
		    <% call csMakeList(agstrTenpoDataTbl,0,1,aglngTenpoCd,false,agintTenpoDataCnt) %>
<%		end if%>
			</select>
<% else %>
            <input type="hidden" name="selSakiTenpo" value="<%=aglngSakiTenpoCd%>">
            <%=agstrSakiTenpoNm%><br>
<% end if %>				
        </td></tr>  
 	<tr height="25px">  
    <!--振替先部門名-->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>"><font color="white">部門</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
<% if aglngSakiBumonCd = "" or (agstrProcID = "GGF020_SHINKI") then%>
			<select name="selSakiBumon" style="WIDTH:100%" size="1">
			</select>
<% else %>
            <input type="hidden" name="selSakiBumon" value="<%=aglngSakiBumonCd%>">
            <%=agstrSakiBumonNm%><br>
<% end if %>
        </td></tr>				
<!-- add-sta 2005/10/05 by H.Abe Rev 5.10.11 -->
	<tr height="25px">
	<!-- 管理番号 -->
		<td nowrap bgcolor="<% = GG_TABLE_TITLE %>" colspan="2"><font color="white">管理番号</font></td>
		<td nowrap bgcolor="<% = GG_TABLE_FIELD %>" colspan="2">
<%	If aglngSakiBumonCd = "" or (agstrProcID = "GGF020_SHINKI") Then
		If CStr(aglngKanriNumber) = "0" Then %>
			<input type="text" style="text-align:right;" maxlength="10" name="hidKanriNumber" value="">
<%		Else %>
			<input type="text" style="text-align:right;" maxlength="10" name="hidKanriNumber" value="<%= aglngKanriNumber %>">
<%		End If
	Else
		If CStr(aglngKanriNumber) = "0" Then %>
			&nbsp;
<%		Else %>
			<%= aglngKanriNumber %> 
<%		End If
	End If %>
		</td>
	</tr>
<!-- add-end 2005/10/05 by H.Abe Rev 5.10.11 -->
	</table>	
    <span id="spnFurikaebi2">&nbsp;</span>
	<input type="hidden" name="hidTenpoKbn" value="<% = agintTenpoKbn %>">              <!--店舗区分-->
	<input type="hidden" name="hidProcID" value="<% = agstrProcID %>">                  <!--プログラムID-->
	<input type="hidden" name="hidShimeFlg" value="<% = aglngShimeFlg %>">              <!--締フラグ-->
	<input type="hidden" name="hidNouhinbi" value="<% = agstrNouhinbi %>">              <!--納品日-->
	<input type="hidden" name="hidFurikaeKbn" value="<% = aglngFurikaeKbn %>">          <!--振替区分-->
	<input type="hidden" name="hidRcdNumber" value="0">                         
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidUpFlg" value="0">
	<input type="hidden" name="hidSessionID" value="<%=agstrSessionID%>">
	<input type="hidden" name="hidSysDate" value="<% = agstrSysDate %>">				
<!-- add-sta 2005/10/12 by H.Abe -->
<%	If aglngSakiBumonCd = "" or (agstrProcID = "GGF020_SHINKI") Then%>
<!--	<input type="hidden" name="hidKanriNumber" value="<% = cfSetZero(Request("txtKanriNumber")) %>"> -->
<%	Else %>
	<input type="hidden" name="hidKanriNumber" value="<% = cfSetZero(aglngKanriNumber) %>">
<%	End If %>
<!-- add-end 2005/10/12 by H.Abe -->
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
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
		Call csOutputLogTxt(err.number, "afGetTenpoKbn(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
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
		Call csOutputLogTxt(err.number, "afGetTenpo(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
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
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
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
		Call csOutputLogTxt(err.number, "afGetBumon(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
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

function afGetKamoku()
'************************************************************************
'*  関数名　　: function afGetKamoku() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の科目データ取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2005/04/17 Ver 001 版数を001とする  by toho大森
'*            : 2005/10/26 Rev 5.10.11 客注対応 by 安倍
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL				'SQL文

	afGetKamoku = false
	
	'企業仕入先マスタからデータ取得
	apstrSQL = "SELECT 科目CD,科目名称"
	apstrSQL = apstrSQL & " FROM M_科目"
	apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd
	apstrSQL = apstrSQL & " AND 集計区分 = 0 "
	apstrSQL = apstrSQL & " ORDER BY 科目CD"

	select case cfMkArraySearchData(apstrSQL,agintKamokuDataCnt,agstrKamokuDataTbl,True)
	case SQL_SUCCESS
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML(1)
		exit function
	case SQL_NG
	'エラー
		Call csOutputLogTxt(err.number, "afGetKamoku(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
		call asErrorHTML(99)
		exit function
	end select
	
	afGetKamoku = true

End function

function afGetKessanbi()
'************************************************************************
'*  関数名　　: function afGetKessanbi()
'*  版数　　　: 001
'*  機能概要　: 決算日の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文
    Dim apintTempDataCnt        'データ件数
    Dim apstrTempDataTbl()      'データ

    afGetKessanbi = false

    '店舗マスタからデータ取得
    apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ"
    apstrSQL = apstrSQL & " FROM M_企業"
    apstrSQL = apstrSQL & " WHERE 企業CD = " & aglngKigyoCd

    select case cfMkArraySearchData(apstrSQL,apintTempDataCnt,apstrTempDataTbl,True)
    case SQL_DATA_NONE
    '検索データ無し
        call asErrorHTML(2)
        exit function
    case SQL_NG
    'エラー
		Call csOutputLogTxt(err.number, "afGetKessanbi(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    agstrKessanbi = Right("00" & apstrTempDataTbl(0,0),2)       '決算日
    agintGetsudoFlg = apstrTempDataTbl(1,0)                     '月度ﾌﾗｸﾞ

    afGetKessanbi = true

end function

function afGetShimeNengatsu()
'************************************************************************
'*  関数名　　: function afGetShimeNengatsu()
'*  版数　　　: 001
'*  機能概要　: 在庫締年月の取得
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了、False:異常終了
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'*            : 2010/06/01 Rev 10.6.1 単価設定機能追加対応:ﾛｸﾞ出力機能追加 by宮本
'************************************************************************
    Dim apstrSQL                'SQL文

    afGetShimeNengatsu = false

    apstrSQL = "SELECT 締年月 FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD=" & aglngKigyoCd

    select case cfGetSearchData(apstrSQL,agstrShimeNengetsu,true)
    case SQL_SUCCESS
    case SQL_DATA_NONE
        agstrShimeNengetsu = ""
    case SQL_NG
		Call csOutputLogTxt(err.number, "afGetShimeNengatsu(list.asp):" & err.Description & "【SQL】" & apstrSQL, "Error", "ggf030")
        call asErrorHTML(99)
        exit function
    end select

    afGetShimeNengatsu = true

end function

sub afSetTaisyouHanni()
'************************************************************************
'*  関数名　　: sub afSetTaisyouHanni()
'*  版数　　　: 001
'*  機能概要　: 対象範囲の設定
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/15 Ver 001 版数を001とする  by 田代
'************************************************************************
    Dim apstrShimebi        '締日
    Dim apstrGetsudo        '月度
    Dim apstrWork           'ワーク

    if agstrShimeNengetsu <> "" then
    '在庫締が行われている
        '対象範囲From(締年月の翌月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",1,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(締年月の翌々月度の終了日)
        Call csGetGetudoDate(LEFT(DATEADD("m",2,agstrShimeNengetsu & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    else
    '在庫締が行われてない
        'システム日付の月度を取得
        Call csGetGetudo(Format(now,"yyyy/mm/dd"),agstrKessanbi,agintGetsudoFlg,apstrGetsudo)
        '対象範囲From(システム日付の前月度の開始日)
        Call csGetGetudoDate(LEFT(DATEADD("m",-1,apstrGetsudo & "/01"),7) _
            ,agstrKessanbi,agintGetsudoFlg,agstrTaisyoubiFrom,apstrWork)
        '対象範囲To(システム日付の月度の終了日)
        Call csGetGetudoDate(apstrGetsudo,agstrKessanbi,agintGetsudoFlg,apstrWork,agstrTaisyoubiTo)
    end if

end sub

function afCrtHtml_InputDate(ByVal apstrYear,ByVal apstrMounth,ByVal apstrDate _
							,ByVal apstrYoubi,Byval apstrGetYoubi,Byval apstrDefaultDate)
'************************************************************************
'*  関数名　　: function afCrtHtml_InputDate()
'*  版数　　　: 001
'*  機能概要　: 日付入力部のHtml作成
'*  引数　　　: ByVal apstrYear 年のオブジェクト名
'*  　　　　　: ByVal apstrMounth 月のオブジェクト名
'*  　　　　　: ByVal apstrDate 日のオブジェクト名
'*  　　　　　: ByVal apstrYoubi 曜日のオブジェクト名
'*  　　　　　: ByVal apstrGetYoubi 曜日取得関数名
'*  　　　　　: ByVal apstrDefaultDate 初期表示値
'*  戻り値　　: 日付入力部のHtml
'*  備考　　　: デフォルトをシステム日付とする
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  更新履歴　: 2010/06/01 Rev 10.6.1 単価設定機能追加対応:年表示修正 by宮本
'************************************************************************
    Dim aplngNow            'システム日付
    Dim aplngNow_Year       'システム日付(年)
    Dim aplngNow_Month      'システム日付(月)
    Dim aplngNow_Day        'システム日付(日)
    Dim aplngNow_Week       'システム日付(曜日)
    Dim aplngIdx            'ループカウンタ
    Dim apstrHtml           'HTML
    Dim aplngNow_Year2      '日付(年)
    
    'システム日付の取得
    aplngNow = apstrDefaultDate
    aplngNow_Year = DatePart("yyyy",left(cfSetDatetime(),10)) 
    aplngNow_Year2 = DatePart("yyyy",aplngNow) '表示用
    aplngNow_Month = DatePart("m",aplngNow) 
    aplngNow_Day = DatePart("d",aplngNow) 
    aplngNow_Week = "(" & Format(apstrDefaultDate,"aaa") & ")"
    
	'年:システム日付-2～システム日付+2で表示
    Response.Write("<select name='" & apstrYear & "' size='1' style='HEIGHT: 20px; WIDTH: 55px' onchange='" & apstrGetYoubi & ";'>" & vbCrLf) 
    for aplngIdx = aplngNow_Year - ZAIKO_YEARRANGE to  aplngNow_Year+1
        if aplngIdx = aplngNow_Year2 then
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
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/02/28 Ver 001 版数を001とする  by 田代
'*  　　　　　: Rev 22.1.21 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 井上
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
    parent.fraCommand.imgKensaku.setAttribute("disabled", true);
    parent.fraCommand.imgKensaku.src="../images/kensakukaishi_disable.gif";
	parent.fraList.frmSearch.submit();
}

//初期値設定
function afSetDefault()
{
<% if aglngMotoTenpoCd = "" or agstrProcID = "GGF020_SHINKI" then %>
	<% if aglngSakiBumonCd_D <> "NOSELECT" and aglngSakiBumonCd_D <> "" then%>
		csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,<%=aglngSakiBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);
	<% else%>
		csChgSecondListValue(frmSearch.selSakiBumon,frmSearch.selSakiTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
	<% end if%>	
	<% if aglngMotoBumonCd_D <> "NOSELECT" and aglngMotoBumonCd_D <> "" then%>
		csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,<%=aglngMotoBumonCd_D%>,false,false,valBumon,txtBumon,cntBumon);
	<% else%>
		csChgSecondListValue(frmSearch.selMotoBumon,frmSearch.selMotoTenpo.selectedIndex,null,false,false,valBumon,txtBumon,cntBumon);
	<% end if%>	
    afGetYoubi();
<% elseif (agstrProcID = "GGF010" AND (aglngShimeFlg = "1" OR agstrFurikaebi > Format(now,"yyyy/mm/dd"))) or agstrProcID = "GGF020_SHINKI" then %>
    frmSearch.selYear.value = "<%=DatePart("yyyy",agstrFurikae_D)%>";
    frmSearch.selMonth.value = "<%=RIGHT("0" & DatePart("m",agstrFurikae_D),2)%>";    
    frmSearch.selDay.value = "<%=RIGHT("0" & DatePart("d",agstrFurikae_D),2)%>";   
    afGetYoubi();
<% end if %>
}

//振替日の曜日取得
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
    var apstrDate = frmSearch.selYear.value + "/" + frmSearch.selMonth.value

    //編集中の場合、編集内容を破棄するか確認
    if (parent.fraCommand.frmMenu.hidCommandPhase.value == "1"){
        if (confirm("変更された内容が無効になります。よろしいですか？")==false){
            return false;
        }
    }

	//振替日の妥当性チェック
	if (asChkDate(frmSearch.selYear,frmSearch.selMonth,frmSearch.selDay)==false){return false;}

    apstrDate = apstrDate + "/" + frmSearch.selDay.value;
    
    //未来日付は指定できない
  //  if (apstrDate > "<%=Format(now,"yyyy/mm/dd")%>"){
  //      alert("未来日付は指定できません");
  //      frmSearch.selYear.focus();
  //      return false;
  //  }

<% if agstrProcID = "GGF010" then %>
    //日付範囲チェック
    if ((apstrDate < "<%=agstrTaisyoubiFrom%>") || (apstrDate > "<%=agstrTaisyoubiTo%>")){
        alert("在庫管理日付範囲以外の入力はできません");
        parent.fraList.frmSearch.selYear.focus();
        return false;
    }
<% end if %>

<% if aglngSakiTenpoCd = "" or agstrProcID = "GGF020_SHINKI" then %>    
    //振替先と振替元が同一店舗でないかチェック
    if (frmSearch.selSakiTenpo.value == frmSearch.selMotoTenpo.value
        && frmSearch.selSakiBumon.value == frmSearch.selMotoBumon.value){
        alert("振替先と振替元が同じです");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% if agintTenpoKbn <> "1" then %>    
    //振替先と振替元が同一店舗でないかチェック
    if (frmSearch.selSakiTenpo.value != <%=aglngTenpoCd%>
        && frmSearch.selMotoTenpo.value != <%=aglngTenpoCd%>){
        alert("自店舗以外の振替は入力できません");
        frmSearch.selMotoTenpo.focus();
        return false;
    }    
    <% end if %>
<% end if %>
	return true;
}

//日付妥当性チェック
function asChkDate(apstrYear,apstrMonth,apstrDay)
{
	//日付チェック
	<% csChkDate "apstrYear","apstrMonth","apstrDay" %>
}
-->

</script>
