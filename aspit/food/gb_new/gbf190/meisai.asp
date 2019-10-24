<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
'*  ファイル名    : meisai.asp
'*  版数          : 001
'*  機能概要      : 明細画面を表示
'*  備考          :
'*  更新履歴　	  : 2008/12/24 Rev 8.12.24 新規作成  by T.Yamamura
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
<link rel="StyleSheet" type="text/css" href="<% =  WORK_STYLESHEET %>">
<script Language="JavaScript">
<!--

//ブラウザの戻るボタンを無効化
history.forward();

function asjSearchSubmit() {
    var chkCnt = fraMeisai.hidchkCnt.value
    var chkflg = 0;
    
    if (chkCnt == 1) {
       if (fraMeisai.chkKakunin.checked == true) {
            chkflg = 1;      
       } 
    } else {
        for (var i=0 ;i < chkCnt; i++) { 
            if (fraMeisai.chkKakunin[i].checked == true) {
                chkflg = 1;
                break;
            }
        }
    }
    
    if (chkflg == 0) {
        alert("確認を１つ以上チェックしてください");
        return false;
    }
    parent.fraCommand.afDisabled();
    fraMeisai.hidUpdFlg.value = "1";	
	fraMeisai.submit();
}

-->
</script>
</head>

<%

	Dim xSQL
	Dim agstrSessionID			'SESSIONID
	Dim agstrSystemDate			'システム日付
	Dim agstrSyainCd            '社員ＣＤ	
	Dim aglngKigyoCd			'引継企業CD
	Dim aglngTenpoCd            '引継店舗CD
	Dim agCntNmData()			'カウント名称データ
	Dim aglngTotalData			'検索データ総数
	Dim agstrTblData()			'検索データ
	Dim agstrResultFlg			'検索結果フラグ
	Dim search					'検索条件フラグ(1:月度 2:範囲指定)
	Dim agintJugyoinKbn			'社員区分
	
	Dim agstrBusyoCD			'部署CD
	Dim agstrKanrikbnCD			'管理区分CD
	
	Dim agSessionProcid			'SESSION("PROCID")
	Dim agFcZerKigyoCd			'FCザー企業CD
	Dim agFcZeeKigyoCd			'FCジー企業CD
	Dim agKigyoNm2				'企業名称2（M_企業.企業略称）
	Dim agKigyoAll				'FCザーで企業未指定時の企業リスト
	Dim agintHyojiShozoku		'表示所属
	Dim enableGroupBusyo		'出力単位（部署）
	Dim enableGroupKanrikbn		'出力単位（管理区分）
	Dim apintKintaiDataCnt
	Dim apstrKintaiDataTbl()
	
	
	'メイン
	call asMain
	
	'データベース切断
	call cfCloseDatabase
	
Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	search = request("selSearch")
	agintJugyoinKbn	= request("cbxJugyoin")
	agstrBusyoCD = request("xselBushoName")
	agstrKanrikbnCD = request("selKanriKbnList")
	
	agSessionProcid = SESSION("PROCID")
	'企業CD
	if agSessionProcid = "GBF191" then
		' FCジー用
		aglngKigyoCd = request("selKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZeeKigyoCd
		select case cfGetSearchData(xSQL,agKigyoNm2,false)
		case SQL_NG
			call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbf190")
			call asErrorHTML(99)
			exit sub
		case SQL_DATA_NONE
			call asErrorHTML(0)
			exit sub
		end select
		
	elseif agSessionProcid = "GBF192" then
		' FCザー用
		aglngKigyoCd = request("selFcZeeKigyoList")
		agFcZerKigyoCd = request("selKigyoList")
		agFcZeeKigyoCd = request("selFcZeeKigyoList")
		if aglngKigyoCd = "0" then
			aglngKigyoCd = request("selKigyoAll")
			agKigyoAll = Split(request("selKigyoAll"), ",")
			agFcZeeKigyoCd = "0"
			xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZerKigyoCd
			select case cfGetSearchData(xSQL,agKigyoNm2,false)
			case SQL_NG
				call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbf190")
				call asErrorHTML(99)
				exit sub
			case SQL_DATA_NONE
				call asErrorHTML(0)
				exit sub
			end select
		elseif aglngKigyoCd = agFcZerKigyoCd then
			aglngKigyoCd = agFcZerKigyoCd
			agFcZerKigyoCd = "0"
			agFcZeeKigyoCd = "0"
		else
			xSQL = "SELECT 企業略称 FROM M_企業 WHERE 企業CD = " & agFcZerKigyoCd
			select case cfGetSearchData(xSQL,agKigyoNm2,false)
			case SQL_NG
				call csOutputLogTxt(err.number, "asMain(meisai.asp):" & err.Description & "【SQL】" & xSQL, "Error","gbf190")
				call asErrorHTML(99)
				exit sub
			case SQL_DATA_NONE
				call asErrorHTML(0)
				exit sub
			end select
		end if
	else
		' 通常版
		aglngKigyoCd = Session("wk_ComCD")
	end if
	
	'店舗CD
	if request("hidTenpo") = "NOSELECT" then
		aglngTenpoCd = ""
	else
		aglngTenpoCd = Request("hidTenpo")
	end if
	
	'社員CD
	if (request("txtSyainCd") = null or request("txtSyainCd") = "") then
		agstrSyainCd = ""
	else
		agstrSyainCd = request("txtSyainCd")
	end if
	'表示所属
	if (request("rdoHyojiShozoku") = null or request("rdoHyojiShozoku") = "") then
		agintHyojiShozoku = "1"
	else
		agintHyojiShozoku = request("rdoHyojiShozoku")
	end if
	'出力単位（部署）
	if request("chkEnableBusho") = "1" then
		enableGroupBusyo = true
	else
		enableGroupBusyo = false
	end if
    '出力単位（管理区分）
	if request("chkEnableKanrikbn") = "1" then
		enableGroupKanrikbn = true
	else
		enableGroupKanrikbn = false
	end if


    if request("hidUpdFlg") = "1" then
	    if Not (afUpdErrFile()) then
		    exit sub
	    end if
        call asErrorHTML("UPDATE")
    else
	    if Not (afGetKintaiMenu()) then
		    exit sub
	    end if
        call asCreate_MeisaiHTML
	end if
	
end sub
%>

<%
Sub asCreate_MeisaiHTML()
'************************************************************************
'*  関数名　　: function asCreate_HTML() 
'*  版数　　　: 001
'*  機能概要　: 勤怠取込エラーリストHTML作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/24 Ver 8.12.24 新規作成 by T.Yamamura
'************************************************************************
Dim xIdx
Dim xKdx
Dim xHyoujiFlg
%>

<body onload="parent.fraCommand.afDisabled_Off();">
    <form name="fraMeisai" method="post" action="meisai.asp" target="fraMeisai">
        <table width="960px" align="center" border="0" cellspacing="0" cellpadding="0">
	        <tr>
		        <td width="50%" height="30px" align="right" valign="top">
			        <input type="button" value="更新" id="btnSubmit" name="btnSubmit" style="width:100px;height:23px;" onclick="asjSearchSubmit();">
		        </td>
	        </tr>
       </table>
       <table align="center" width="960px" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = WORK_TABLE_BORDERCOLOR %>" bordercolordark="<% = WORK_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = WORK_TABLE_BORDERCOLORLIGHT %>">
<!--タイトル-->
	       <tr nowrap align="center" height="22px" bgcolor="<% = WORK_TABLE_TITLE %>">
		       <td width="30px" rowspan="2"><font color="white">確認</font></td>
			   <td width="70px" rowspan="2"><font color="white">社員コード</font></td>
			   <td width="120px" rowspan="2"><font color="white">氏名</font></td>
			   <td width="80px" rowspan="2"><font color="white">年月日</font></td>
			   <td width="170px" rowspan="2"><font color="white">所属店舗名</font></td>
			   <td width="170px" rowspan="2"><font color="white">入力店舗名</font></td>
			   <td width="40px" rowspan="2"><font color="white">出勤</font></td>
			   <td width="40px" rowspan="2"><font color="white">退勤</font></td>
			   <td width="80px" rowspan="1" colspan="2"><font color="white">休憩1</font></td>
			   <td width="80px" rowspan="1" colspan="2"><font color="white">休憩2</font></td>
			   <td width="80px" rowspan="1" colspan="2"><font color="white">休憩3</font></td>
		   </tr>
		   <tr nowrap align="center" height="22px" bgcolor="<% = WORK_TABLE_TITLE %>">
			   <td width="40px" rowspan="1" colspan="1"><font color="white">開始</font></td>
			   <td width="40px" rowspan="1" colspan="1"><font color="white">終了</font></td>
			   <td width="40px" rowspan="1" colspan="1"><font color="white">開始</font></td>
		 	   <td width="40px" rowspan="1" colspan="1"><font color="white">終了</font></td>
			   <td width="40px" rowspan="1" colspan="1"><font color="white">開始</font></td>
			   <td width="40px" rowspan="1" colspan="1"><font color="white">終了</font></td>
		   </tr>	    
<!--データ一覧-->
		   <% xHyoujiFlg = "0" %>
           <% xKdx = 0%>
		   <% for xIdx=0 to apintKintaiDataCnt-1 %>
		       <% if xHyoujiFlg = "0"  then %>
		       <tr nowrap align="left" height="22px" bgcolor="<% = SELL_TABLE_FIELD %>">
				   <td>&nbsp;&nbsp;</td>
				   <td align="right"><% =apstrKintaiDataTbl(3,xIdx)%>&nbsp;</td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(5,xIdx)%></td>
				   <td>&nbsp;<% =format(apstrKintaiDataTbl(6,xIdx),"yyyy/mm/dd")%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(8,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(26,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(10,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(12,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(14,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(16,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(18,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(20,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(22,xIdx)%></td>
				   <td>&nbsp;<% =apstrKintaiDataTbl(24,xIdx)%></td>
			   </tr>
			   <% xHyoujiFlg = "1" %>
			   <% xIdx = xIdx - "1" %>
			   <% else if xHyoujiFlg = "1" then%>
		       <tr nowrap align="left" height="22px" bgcolor="<% = WORK_TABLE_FIELD %>">
                   <%if apstrKintaiDataTbl(0,xIdx) = "1" then%>
 				       <td align="center">済</td>
                           <input type="hidden" name="hidRdoConfirm" value="SUMI">
                   <% else %>
				       <td align="center">
                       <input type="checkbox" id="chkKakunin" name="chkKakunin" value="<%=xIdx%>">
                       <% xKdx = xKdx +1%>
               </td>                   
			       <%end if %>
			   <td>&nbsp;</td>
			   <td>&nbsp;</td>
			   <td>&nbsp;</td>
			   <td>&nbsp;</td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(27,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(11,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(13,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(15,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(17,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(19,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(21,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(23,xIdx)%></td>
			   <td>&nbsp;<% =apstrKintaiDataTbl(25,xIdx)%></td>
               <input type="hidden" name="hidKigyoCd" value="<%=apstrKintaiDataTbl(2,xIdx)%>">
               <input type="hidden" name="hidSyainCd" value="<%=apstrKintaiDataTbl(3,xIdx)%>">
               <input type="hidden" name="hidNengathi" value="<%=apstrKintaiDataTbl(6,xIdx)%>">
               <input type="hidden" name="hidInpTenp" value="<%=apstrKintaiDataTbl(28,xIdx)%>">
			</tr>
 			   <% if xIdx <> apintKintaiDataCnt-1 then%>               
                   <% if (Cstr(apstrKintaiDataTbl(1,xIdx)) <> Cstr(apstrKintaiDataTbl(1,xIdx+1))) or (Cstr(apstrKintaiDataTbl(3,xIdx)) <> Cstr(apstrKintaiDataTbl(3,xIdx+1))) or (Cstr(apstrKintaiDataTbl(6,xIdx)) <> Cstr(apstrKintaiDataTbl(6,xIdx+1))) then %>
			           <% xHyoujiFlg = "0" %>
			       <% end if %>
			   <% end if %>
		   <% end if %>
	       <% end if %>
	   <% next %>
        <input type="hidden" name="hidUpdFlg">
        <input type="hidden" name="hidchkCnt" value="<%=xKdx%>">
        <input type="hidden" name="hidUpdCnt" value="<%=apintKintaiDataCnt%>">
        </table>
     </form>
</body>

<%
end sub
%>

<%
function afGetKintaiMenu()
'************************************************************************
'*  関数名　　: function afGetHibetuMenu() 
'*  版数　　　: 001
'*  機能概要　: 検索条件のB_勤怠ｴﾗｰFのデータ取得
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/24 Ver 8.12.24 新規作成 by T.Yamamura
'************************************************************************  
Dim xSql
Dim xIdx
Dim xDateFr
Dim xDateTo
Dim xselBushoName
Dim xselKanriKbnList
Dim xSyainNM
Dim xBusyo
	
	afGetKintaiMenu = false
	
	if request("txtSyainCd") = ""  then
		%>
		<script Language="JavaScript">
			parent.fraList.idSyainNm.innerText = "";
		</script>
		<%
	else

		xSql = "SELECT 氏名 FROM M_社員 WHERE 企業CD IN (" & aglngKigyoCd  & ") AND 社員CD = " & agstrSyainCd
		
		objRs.Open xSql,objConn
		if err<>0 then
			call csOutputLogTxt(err.number, "afGetKintaiMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbf190")
			call asErrorHTML(99)
			exit function
		end if	
		if objRs.eof or objRs.bof then
			objRs.close			  '該当データ無し
			call asErrorHTML("SQL_DATA_NONE")
			%>
			<script Language="JavaScript">
				parent.fraList.idSyainNm.innerText = "";
			</script>
			<%	
			exit function
		end if
		xSyainNM = ""
		xSyainNM = objRs("氏名")
		objRs.close
		%>
		<script Language="JavaScript">
			parent.fraList.idSyainNm.innerText = "<%=xSyainNM%>";
		</script>
		<% 
	end if	
	
	
	xDateFr = request("selDateFrY") & "/" & right("0" & request("selDateFrM"),2) & "/" & right("0" & request("selDateFrD"),2)
	xDateTo = request("selDateToY") & "/" & right("0" & request("selDateToM"),2) & "/" & right("0" & request("selDateToD"),2)

	'データ取得	
	xSql = "SELECT B_勤怠ｴﾗｰF.確認フラグ,B_勤怠ｴﾗｰF.企業CD,B_勤怠ｴﾗｰF.企業CD,B_勤怠F.社員CD, B_勤怠ｴﾗｰF.社員CD "
	xSql = xSql & ",M_社員.氏名,B_勤怠F.年月日, B_勤怠ｴﾗｰF.年月日, A.店舗名称, B.店舗名称"
	xSql = xSql & ",B_勤怠F.出勤時間, B_勤怠エラーF.出勤時間, B_勤怠F.退勤時間, B_勤怠エラーF.退勤時間 "
	xSql = xSql & ",B_勤怠F.休憩1開始時間, B_勤怠エラーF.休憩1開始時間, B_勤怠F.休憩1終了時間, B_勤怠エラーF.休憩1終了時間 "
	xSql = xSql & ",B_勤怠F.休憩2開始時間, B_勤怠エラーF.休憩2開始時間, B_勤怠F.休憩2終了時間, B_勤怠ｴﾗｰF.休憩2終了時間 "
	xSql = xSql & ",B_勤怠F.休憩3開始時間, B_勤怠ｴﾗｰF.休憩3開始時間, B_勤怠F.休憩3終了時間, B_勤怠ｴﾗｰF.休憩3終了時間 "
	xSql = xSql & ",C.店舗名称, D.店舗名称 , B_勤怠ｴﾗｰF.入力店舗CD "
	xSql = xSql & ",CASE WHEN B_勤怠ｴﾗｰF.出勤時間<日付切替時刻 THEN 1 ELSE 0 END as 日付またぎﾌﾗｸﾞ"
	xSql = xSql & " FROM "
	'表示対象のKEY（企業･社員･年月日）を元ﾃｰﾌﾞﾙとする
	xSql = xSql & " (SELECT DISTINCT B_勤怠ｴﾗｰF.企業CD,B_勤怠ｴﾗｰF.社員CD,B_勤怠ｴﾗｰF.年月日 "
	xSql = xSql & "     FROM B_勤怠ｴﾗｰF"
	xSql = xSql & "     LEFT JOIN B_勤怠F"
	xSql = xSql & "       ON  B_勤怠ｴﾗｰF.企業CD = B_勤怠F.企業CD"
	xSql = xSql & "       AND B_勤怠ｴﾗｰF.社員CD = B_勤怠F.社員CD"
	xSql = xSql & "       AND B_勤怠ｴﾗｰF.年月日 = B_勤怠F.年月日"
	xSql = xSql & "     WHERE B_勤怠エラーF.企業CD = " & aglngKigyoCd
    xSql = xSql & "       AND B_勤怠ｴﾗｰF.ｴﾗｰﾌﾗｸﾞ=1"
	'従業員
	if request("txtSyainCd") <> "" then
		xSql = xSql & " AND B_勤怠ｴﾗｰF.社員CD = " & request("txtSyainCd") 
	end if    
    '対象年月日FROM
	if request("selDateFrY") <> "" then
		xSql = xSql & " AND B_勤怠ｴﾗｰF.年月日 >='" & xDateFr & "' "
	end if
    '対象年月日TO
	if request("selDateToY") <> "" then
		xSql = xSql & " AND B_勤怠ｴﾗｰF.年月日 <='" & xDateTo & "' "
	end if    
    '店舗CD
	if aglngTenpoCd <> "" then
		xSql = xSql & "   AND (B_勤怠エラーF.店舗CD = " & aglngTenpoCd  
		xSql = xSql & "     OR B_勤怠エラーF.入力店舗CD = " & aglngTenpoCd 
		xSql = xSql & "     OR B_勤怠F.店舗CD = " & aglngTenpoCd 
		xSql = xSql & "     OR B_勤怠F.入力店舗CD = " & aglngTenpoCd & ") "
	end if
	'部署CD
	if InStr(request("xselBushoName"), "NOSELECT") = 0 then
		xselBushoName = split(request("xselBushoName"),", ")
	    if ubound(xselBushoName) >= 0 then
			for xIdx = 0 to ubound(xselBushoName)
			    if xIdx = ubound(xselBushoName) then
			        xBusyo = xBusyo & xselBushoName(xIdx) 
			    else
			    xBusyo = xBusyo & xselBushoName(xIdx) & ","            
			    end if
			next
            xSql = xSql &" AND ( B_勤怠エラーF. 部署CD IN ( " & xBusyo & ")"
            xSql = xSql &"          OR B_勤怠F. 部署CD IN ( " & xBusyo & "))"
        end if
    end if	
	xSql = xSql & ") B_出力KEY"
	
	xSql = xSql & " LEFT JOIN B_勤怠ｴﾗｰF"
	xSql = xSql & "      ON  B_出力KEY.企業CD = B_勤怠ｴﾗｰF.企業CD "
	xSql = xSql & "      AND B_出力KEY.社員CD = B_勤怠ｴﾗｰF.社員CD "
	xSql = xSql & "      AND B_出力KEY.年月日 = B_勤怠ｴﾗｰF.年月日 "
	xSql = xSql & " LEFT JOIN B_勤怠F"
	xSql = xSql & "      ON  B_出力KEY.企業CD = B_勤怠F.企業CD "
	xSql = xSql & "      AND B_出力KEY.社員CD = B_勤怠F.社員CD "
	xSql = xSql & "      AND B_出力KEY.年月日 = B_勤怠F.年月日 "
	xSql = xSql & " LEFT JOIN M_店舗 A"
	xSql = xSql & "      ON  B_勤怠F.企業CD = A.企業CD "
	xSql = xSql & "      AND B_勤怠F.店舗CD = A.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 B"
	xSql = xSql & "      ON  B_勤怠ｴﾗｰF.企業CD = B.企業CD "
	xSql = xSql & "      AND B_勤怠ｴﾗｰF.店舗CD = B.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 C"
	xSql = xSql & "      ON  B_勤怠F.企業CD = C.企業CD "
	xSql = xSql & "      AND B_勤怠F.入力店舗CD = C.店舗CD "
	xSql = xSql & " LEFT JOIN M_店舗 D"
	xSql = xSql & "      ON  B_勤怠ｴﾗｰF.企業CD = D.企業CD "
	xSql = xSql & "      AND B_勤怠ｴﾗｰF.入力店舗CD = D.店舗CD "
	xSql = xSql & " LEFT JOIN M_社員"
	xSql = xSql & "      ON  B_勤怠F.企業CD = M_社員.企業CD "
	xSql = xSql & "      AND B_勤怠F.社員CD = M_社員.社員CD "
	xSql = xSql & " LEFT JOIN M_勤怠基本"
	xSql = xSql & "      ON  B_勤怠F.企業CD = M_勤怠基本.企業CD "

 	'確認状況判定用サブクエリJOIN
	select case request("chkRdoConfirm")
	case "0" ,"1"
		xSql = xSql & " LEFT JOIN (select 企業CD,社員CD,年月日,"
		if request("chkRdoConfirm") = "0" then
			xSql = xSql & "MIN(確認ﾌﾗｸﾞ) as 判定用確認ﾌﾗｸﾞ "
		else
			xSql = xSql & "MAX(確認ﾌﾗｸﾞ) as 判定用確認ﾌﾗｸﾞ "
		end if
		xSql = xSql & "     FROM B_勤怠ｴﾗｰF GROUP BY 企業CD,社員CD,年月日) 確認判定用ｴﾗｰF "
		xSql = xSql & "  ON  B_勤怠F.企業CD = 確認判定用ｴﾗｰF.企業CD "
		xSql = xSql & "  AND B_勤怠F.社員CD = 確認判定用ｴﾗｰF.社員CD "
		xSql = xSql & "  AND B_勤怠F.年月日 = 確認判定用ｴﾗｰF.年月日 "
	end select 
	
	xSql = xSql & "WHERE B_勤怠ｴﾗｰF.企業CD = " & aglngKigyoCd    
    
 	'管理区分
 	xselKanriKbnList = split(request("selKanriKbnList"),", ")	
	if InStr(request("selKanriKbnList"), "NOSELECT") = 0 then
	    if ubound(xselKanriKbnList) >= 0 then
            xSql = xSql &" AND M_社員.管理区分 IN ( " 
	        for xIdx = 0 to ubound(xselKanriKbnList)
		        if xIdx = ubound(xselKanriKbnList) then
		            xSql = xSql & xselKanriKbnList(xIdx)
                else
		            xSql = xSql & xselKanriKbnList(xIdx) & ","            
                end if
            next
 		    xSql = xSql & ")"
        end if
    end if
   
	'従業員区分
	select case request("rdoJugyoin")
	case "0"
		xSql = xSql & "AND M_社員.社員区分 = 0 "
	case "1"
		xSql = xSql & "AND (M_社員.社員区分 = 1 OR M_社員.社員区分 = 2)"
	case "ALL"
	end select

 	'確認状況
	select case request("chkRdoConfirm")
	case "0"
		xSql = xSql & "AND 判定用確認ﾌﾗｸﾞ= 0 "
	case "1"
		xSql = xSql & "AND 判定用確認ﾌﾗｸﾞ= 1 "
	case "ALL"
	end select 	
           
	xSql = xSql & " ORDER BY B_勤怠F.企業CD,B_勤怠F.社員CD,B_勤怠F.年月日,日付またぎﾌﾗｸﾞ,B_勤怠ｴﾗｰF.出勤時間,B_勤怠ｴﾗｰF.退勤時間 "

	select case cfMkArraySearchData(xSql,apintKintaiDataCnt,apstrKintaiDataTbl,false)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "afGetKintaiMenu(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbf190")
		call asErrorHTML("SQL_NG")
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asErrorHTML("SQL_DATA_NONE")
		exit function
	case SQL_SUCCESS
	end select
	
	afGetKintaiMenu = true
	
End function
%>

<%
function afUpdErrFile()
'************************************************************************
'*  関数名　　: function afUpdErrFile() 
'*  版数　　　: 001
'*  機能概要　: B_勤怠ｴﾗｰF確認フラグ更新
'*  引数　　　: 無し
'*  戻り値　　: true 成功 / false 失敗
'*  備考　　　:
'*  更新履歴　: 2008/12/24 Ver 8.12.24 新規作成 by T.Yamamura
'************************************************************************
Dim xsqlData
Dim xSql
Dim xIdx
Dim arrchkKakunin
Dim apintCont	'更新レコード件数
Dim	arrKigyoCd
Dim	arrSyainCd	
Dim	arrNengathi	
Dim	arrInpTenp	

	afUpdErrFile = false
	
	'チェックボックスにチェックのあるデータのみ更新	
	'ﾄﾗﾝｻﾞｸｼｮﾝ
	objConn.BeginTrans
	arrchkKakunin = split(request("chkKakunin"),",")	
	arrKigyoCd = split(request("hidKigyoCd"),", ")	
	arrSyainCd = split(request("hidSyainCd"),", ")	
	arrNengathi = split(request("hidNengathi"),", ")	
	arrInpTenp = split(request("hidInpTenp"),", ")	
    
    for xIdx = 0 to ubound(arrchkKakunin)
	'B_勤怠ｴﾗｰFのﾃﾞｰﾀ更新	
	xSql = "UPDATE B_勤怠ｴﾗｰF SET "
	xSql = xSql & "確認ﾌﾗｸﾞ= 1, " 
	xSql = xSql & "確認ﾕｰｻﾞID= '" & Session("LogonID") & "',"
	xSql = xSql & "確認更新日付= '" & cfSetDatetime() & "' "
	xSql = xSql & "WHERE 企業CD='" & arrKigyoCd(arrchkKakunin(xIdx)) & "'"
	xSql = xSql & "AND 社員CD='" & arrSyainCd(arrchkKakunin(xIdx)) & "'"
	xSql = xSql & "AND 年月日='" & arrNengathi(arrchkKakunin(xIdx)) & "' "
	xSql = xSql & "AND 入力店舗CD='" & arrInpTenp(arrchkKakunin(xIdx)) & "' "
    
	objconn.execute xSql,apintCont
	
	if err<>0 then'異常終了
		objConn.RollbackTrans 'ﾛｰﾙﾊﾞｯｸ
		call csOutputLogTxt(err.number, "afUpdErrFile(meisai.asp):" & err.Description & "【SQL】" & xSql, "Error","gbf190")
		call asErrorHTML("SQL_NG")
		exit function
	end if
	next
	
	'ｺﾐｯﾄ
	objConn.CommitTrans
	afUpdErrFile = true
	
End function
%>

<%
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2008/12/24 Ver 8.12.24 新規作成 by T.Yamamura
'************************************************************************	
Dim xMsg		'エラーメッセージ
    
	select case pError
	case "SQL_DATA_NONE"
		xMsg = "検索データはありませんでした"
	case "SQL_NG" 
		xMsg = "データベースエラー(管理者に問い合わせてください)"
	case "UPDATE" 
		xMsg = "更新しました"
	end select
	
	'HTML作成
%>
	<body onload="parent.fraCommand.afDisabled_Off();">

	<center>
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="80%" width="100%">
	<tr align="center">
		<td NOWRAP align="center"><font color="red"><strong><%=xMsg%><strong></font></td>
	</tr>
	</table>
	</center>

	</body>
	</html>
<%
end sub
%>
