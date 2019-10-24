<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 001
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2001/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi　
'*  更新履歴　　　: 2009/03/03 Rev 9.1.21 棚卸入力改善 by 北原
'*  更新履歴　　　: 2009/05/26 Rev 9.5.26 分類別棚卸対応 BY Tanaka
'*  更新履歴　　　: 2013/07/02 Rev 13.7.2 項目追加対応(アイビー) BY Esaki
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
dim agDataTbl()		'データ保存配列
dim agPhase			'フェイズフラグ

'在庫基本ﾏｽﾀﾃﾞｰﾀ取得用定数
const agintSHIMENENGETSU = 0	'締年月
const agintTANKAKBN = 1			'単価計算区分
const agintRIRONZAIKOKBN = 2	'理論在庫表示区分
const agintYOBITANAKBN1 = 3		'曜日棚卸区分1
const agintYOBITANAKBN2 = 4		'曜日棚卸区分2
const agintYOBITANAKBN3 = 5		'曜日棚卸区分3
const agintYOBITANAKBN4 = 6		'曜日棚卸区分4
const agintYOBITANAKBN5 = 7		'曜日棚卸区分5
const agintYOBITANAKBN6 = 8		'曜日棚卸区分6
const agintYOBITANAKBN7 = 9		'曜日棚卸区分7
const agintGETSUTANAKBN = 10	'月末棚卸区分	
const agintTANABIKBN = 11		'棚卸日表示区分
const agintTANKATANI = 12       '単価単位使用区分
const agintHATYUTANI = 13	    '発注単位使用区分
const agintTANATANI = 14		'棚卸単位使用区分
const agintTYORITANI = 15		'調理単位使用区分
const agintBUNRUITANAKBN = 16	'分類別棚卸区分	
'2013/07/02 add sta  by Esaki
const agintURIAGESYUKKOFLG = 17	'売上出庫ﾌﾗｸﾞ	
const agintKEIHIKEIJYOKBN = 18	'経費科目在庫計上区分	
const agintTANKAKBN2 = 19	    '単価計算区分2	
const agintTANARIRONKBN = 20	'棚卸理論値使用区分	
const agintBUMONSIYOUKBN = 21	'部門別売上使用区分	
'2013/07/02 add end  by Esaki

	'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("hidPhase") 
	case "1","2"
	'更新&新規登録
		call asDataTouroku()
		exit sub
	case else
	'初期表示
		'画面表示
		select case afDataGet
		case SQL_SUCCESS
		'更新画面表示
			agPhase = 1
			call asHTML
		case SQL_DATA_NONE
		'新規画面表示
			agPhase = 2
			'初期値ｾｯﾄ
'2013/07/02 upd sta  by Esaki
'			redim agDataTbl(agintBUNRUITANAKBN,0)
			redim agDataTbl(agintBUMONSIYOUKBN,0)
'2013/07/02 upd end  by Esaki
			agDataTbl(agintSHIMENENGETSU,0) = null	'締年月
			agDataTbl(agintTANKAKBN,0) = 0			'締年月
			agDataTbl(agintRIRONZAIKOKBN,0) = 0		'理論在庫表示区分
			agDataTbl(agintYOBITANAKBN1,0) = 0		'曜日棚卸区分1
			agDataTbl(agintYOBITANAKBN2,0) = 0		'曜日棚卸区分2
			agDataTbl(agintYOBITANAKBN3,0) = 0		'曜日棚卸区分3
			agDataTbl(agintYOBITANAKBN4,0) = 0		'曜日棚卸区分4
			agDataTbl(agintYOBITANAKBN5,0) = 0		'曜日棚卸区分5
			agDataTbl(agintYOBITANAKBN6,0) = 0		'曜日棚卸区分6
			agDataTbl(agintYOBITANAKBN7,0) = 0		'曜日棚卸区分7
			agDataTbl(agintGETSUTANAKBN,0) = 0		'月末棚卸区分
			agDataTbl(agintTANABIKBN,0) = 0			'棚卸日表示区分		
			agDataTbl(agintTANKATANI,0) = 0			'単価単位使用区分
			agDataTbl(agintHATYUTANI,0) = 0			'発注単位使用区分
			agDataTbl(agintTANATANI,0) = 0			'棚卸単位使用区分
			agDataTbl(agintTYORITANI,0) = 0			'調理単位使用区分
			agDataTbl(agintBUNRUITANAKBN,0) = 0		'分類別棚卸区分
'2013/07/02 add sta  by Esaki
			agDataTbl(agintURIAGESYUKKOFLG,0) = 0	'売上出庫ﾌﾗｸﾞ
			agDataTbl(agintKEIHIKEIJYOKBN,0) = 0	'経費科目在庫計上区分
			agDataTbl(agintTANKAKBN2,0) = 0			'単価計算区分2
			agDataTbl(agintTANARIRONKBN,0) = 0		'棚卸理論値使用区分
			agDataTbl(agintBUMONSIYOUKBN,0) = 0		'部門別売上使用区分
'2013/07/02 add end  by Esaki
			call asHTML
		case SQL_NG
		'エラー
			call asDisplayMsg(99)
			call csOutputLogTxt(Err.Number,"asMain(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf850")
		end select
	end select

End sub

%>

<%
function afDataGet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 1.0.0
'*  機能概要　: 明細データの取得
'*  引数　　　: 無し
'*  戻り値　　: SQL_SUCCESS:データ取得,SQL_DATA_NONE:データ無し,SQL_NG:エラー
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'*　　　　　　: 2002/04/26 Rev 1.1.0 曜日棚卸区分・月末棚卸区分・棚卸日表示区分追加  by 中本
'*  　　　　　: 2009/01/21 Rev 9.1.21 棚卸入力改善 by 北原
'*  　　　　　: 2013/07/02 Rev 13.7.2 項目追加対応(アイビー) BY Esaki
'************************************************************************
dim xTemp

	'SQL文作成
	xStr = "SELECT 締年月,単価計算区分,理論在庫表示区分"
    xStr = xStr & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5"
    xStr = xStr & ",曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,棚卸日表示区分 "
    xStr = xStr & ",単価単位使用区分,発注単位使用区分,棚卸単位使用区分,調理単位使用区分 "
    xStr = xStr & ",分類別棚卸区分 "
'2013/07/02 add sta  by Esaki
    xStr = xStr & ",売上出庫ﾌﾗｸﾞ "
    xStr = xStr & ",経費科目在庫計上区分 "
    xStr = xStr & ",単価計算区分2 "
    xStr = xStr & ",棚卸理論値使用区分 "
    xStr = xStr & ",部門別売上使用区分 "
'2013/07/02 add end  by Esaki

	xStr = xStr & "FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & Session("wk_ComCD")
	'データ取得
	afDataGet = cfMkArraySearchData(xStr,xTemp,agDataTbl,true)
end function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asShinkiHTML() 
'*  版数　　　: 1.0.0
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'*  　　　　　: 2009/01/21 Rev 9.1.21 棚卸入力改善 by 北原
'*  　　　　　: 2013/07/02 Rev 13.7.2 項目追加対応(アイビー) BY Esaki
'************************************************************************
'HTML作成
dim i
'2013/07/02 add sta  by Esaki
Dim xChkFlg_0
Dim xChkFlg_1
'2013/07/02 add end  by Esaki

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
<script Language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
</head>

<body >
	<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
	<tr align="center">
		<td NOWRAP align="center">			
		<form action="meisai.asp" method="post" name="frmKoushin" target="fraMeisai" onsubmit="return false">
			<input type="hidden" name="hidPhase" value="<% = agPhase %>">
			<input type="hidden" name="hidChangeFlg" value=0>
			
			<%'2013/07/02 upd sta  by Esaki%>
			<!--
			<table WIDTH="540px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			-->
			<table WIDTH="600px" height="26px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
			<%'2013/07/02 upd sta  by Esaki%>

			<tr>

				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">締年月</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">

<%
	if cstr(session("comtype")) = CON_ASPIT then
		call asMakeYearList
		Response.Write "年"
		call asMakeMonthList
		Response.Write "月度"
	else
		if isnull(agDataTbl(agintSHIMENENGETSU,0)) = true or agDataTbl(agintSHIMENENGETSU,0) = "" then
			Response.Write "　未処理"
		else
			Response.write "　" & left(agDataTbl(agintSHIMENENGETSU,0),4) & "年" & right(agDataTbl(agintSHIMENENGETSU,0),2) & "月度"
		end if
	end if

%>
				</td>
			</tr>

			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価計算区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintTANKAKBN,0) = "1" Then %> 
					<input type="radio" name="radTankaKbn" value="0" >最終仕入単価
					<input type="radio" name="radTankaKbn" value="1" checked>月別総平均単価
				<% else %>
					<input type="radio" name="radTankaKbn" value="0" checked>最終仕入単価
					<input type="radio" name="radTankaKbn" value="1">月別総平均単価
				<% end if %>
				</td>
			</tr>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">理論在庫表示区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintRIRONZAIKOKBN,0) = "1" Then %> 
					<input type="radio" name="radRZaikoKbn" value="0" >非表示
					<input type="radio" name="radRZaikoKbn" value="1" checked>表示
				<% else %>
					<input type="radio" name="radRZaikoKbn" value="0" checked>非表示
					<input type="radio" name="radRZaikoKbn" value="1">表示
				<% end if %>
				</td>
			</tr>

			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">曜日棚卸区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintYOBITANAKBN1,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn1" value="1" checked>日
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn1" value="0">日
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn1" value="<%=agDataTbl(agintYOBITANAKBN1,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN2,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn2" value="1" checked>月
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn2" value="0">月
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn2" value="<%=agDataTbl(agintYOBITANAKBN2,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN3,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn3" value="1" checked>火
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn3" value="0">火
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn3" value="<%=agDataTbl(agintYOBITANAKBN3,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN4,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn4" value="1" checked>水
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn4" value="0">水
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn4" value="<%=agDataTbl(agintYOBITANAKBN4,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN5,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn5" value="1" checked>木
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn5" value="0">木
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn5" value="<%=agDataTbl(agintYOBITANAKBN5,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN6,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn6" value="1" checked>金
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn6" value="0">金
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn6" value="<%=agDataTbl(agintYOBITANAKBN6,0)%>">
				<% if  agDataTbl(agintYOBITANAKBN7,0) = "1" Then %> 
					<input type="checkbox" name="chkYobiTanaKbn7" value="1" checked>土
				<% else %>
					<input type="checkbox" name="chkYobiTanaKbn7" value="0">土
				<% end if %>
				<INPUT type="hidden" name="hidYobiTanaKbn7" value="<%=agDataTbl(agintYOBITANAKBN7,0)%>">
				</td>
			</tr>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">月末棚卸区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintGETSUTANAKBN,0) = "1" Then %> 
					<input type="radio" name="radGetsuTanaKbn" value="0" >実施しない
					<input type="radio" name="radGetsuTanaKbn" value="1" checked>実施する
				<% else %>
					<input type="radio" name="radGetsuTanaKbn" value="0" checked>実施しない
					<input type="radio" name="radGetsuTanaKbn" value="1">実施する
				<% end if %>
				</td>
			</tr>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">棚卸日表示区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintTANABIKBN,0) = "1" Then %> 
					<input type="radio" name="radTanabiKbn" value="0" >非表示
					<input type="radio" name="radTanabiKbn" value="1" checked>表示
				<% else %>
					<input type="radio" name="radTanabiKbn" value="0" checked>非表示
					<input type="radio" name="radTanabiKbn" value="1">表示
				<% end if %>
				</td>
			</tr>
			<%'2009/01/21 add start by kita%>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">棚卸使用単位</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintTANKATANI,0) = "1" Then %> 
					<input type="checkbox" name="chkTankaTani" value="1" checked onclick="frmKoushin.hidChangeFlg.value=1;chkCheck(0);">単価単位(
					<input type="checkbox" name="chkTankaTani" value="2" onclick="frmKoushin.hidChangeFlg.value=1;chkCheck(1);" >棚卸単位優先)
				<% else %>
					<input type="checkbox" name="chkTankaTani" value="1" onclick="frmKoushin.hidChangeFlg.value=1;chkCheck(0);">単価単位(
					<input type="checkbox" name="chkTankaTani" value="2" checked onclick="frmKoushin.hidChangeFlg.value=1;chkCheck(1);">棚卸単位優先)
				<% end if %>		
				<% if  agDataTbl(agintHATYUTANI,0) = "1" Then %>
					<input type="checkbox" name="chkHatyuTani" value="1" checked onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkHatyuTani.checked==true){frmKoushin.hidHatyuTani.value=1;}else{frmKoushin.hidHatyuTani.value=0;}">発注単位
				<% else %>
					<input type="checkbox" name="chkHatyuTani" value="0" onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkHatyuTani.checked==true){frmKoushin.hidHatyuTani.value=1;}else{frmKoushin.hidHatyuTani.value=0;}">発注単位
				<% end if %>
					<input type="hidden" name="hidHatyuTani" value="<%=agDataTbl(agintHATYUTANI,0)%>">
				<% if  agDataTbl(agintTANATANI,0) = "1" Then %>
					<input type="checkbox" name="chkTanaTani" value="1" checked onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkTanaTani.checked==true){frmKoushin.hidTanaTani.value=1;}else{frmKoushin.hidTanaTani.value=0;}">棚卸単位
				<% else %>
					<input type="checkbox" name="chkTanaTani" value="0" onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkTanaTani.checked==true){frmKoushin.hidTanaTani.value=1;}else{frmKoushin.hidTanaTani.value=0;}">棚卸単位
				<% end if %>
					<input type="hidden" name="hidTanaTani" value="<%=agDataTbl(agintTANATANI,0)%>">		
				<% if  agDataTbl(agintTYORITANI,0) = "1" Then %>
					<input type="checkbox" name="chkTyoriTani" checked onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkTyoriTani.checked==true){frmKoushin.hidTyoriTani.value=1;}else{frmKoushin.hidTyoriTani.value=0;}">調理単位
				<% else %>
					<input type="checkbox" name="chkTyoriTani" onclick="frmKoushin.hidChangeFlg.value=1;if (frmKoushin.chkTyoriTani.checked==true){frmKoushin.hidTyoriTani.value=1;}else{frmKoushin.hidTyoriTani.value=0;}">調理単位
				<% end if %>
					<input type="hidden" name="hidTyoriTani" value="<%=agDataTbl(agintTYORITANI,0)%>">
				</td>
			</tr>
			<%'2009/01/21 add end  by kita%>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">分類別棚卸区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% if  agDataTbl(agintBUNRUITANAKBN,0) = "1" Then %> 
					<input type="radio" name="radBunruiTanaKbn" value="0" onclick="frmKoushin.hidChangeFlg.value=1">実施しない
					<input type="radio" name="radBunruiTanaKbn" value="1" checked onclick="frmKoushin.hidChangeFlg.value=1">実施する
				<% else %>
					<input type="radio" name="radBunruiTanaKbn" value="0" checked onclick="frmKoushin.hidChangeFlg.value=1">実施しない
					<input type="radio" name="radBunruiTanaKbn" value="1" onclick="frmKoushin.hidChangeFlg.value=1">実施する
				<% end if %>
				</td>
			</tr>
			<%'2013/07/02 add sta  by Esaki%>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">売上出庫ﾌﾗｸﾞ</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% If agDataTbl(agintURIAGESYUKKOFLG,0) = "1" Then 
						xChkFlg_0 = ""
						xChkFlg_1 = "checked"
				   Else
						xChkFlg_0 = "checked"
						xChkFlg_1 = ""
				   End If
				%> 
					<input type="radio" name="radUriageSyukkoFlg" value="0" <%=xChkFlg_0%>>売上出庫対象外
					<input type="radio" name="radUriageSyukkoFlg" value="1" <%=xChkFlg_1%>>売上出庫対象
				</td>
			</tr>
			<tr>
				<td width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">経費科目在庫計上区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% If agDataTbl(agintKEIHIKEIJYOKBN,0) = "1" Then 
						xChkFlg_0 = ""
						xChkFlg_1 = "checked"
				   Else
						xChkFlg_0 = "checked"
						xChkFlg_1 = ""
				   End If
				%> 
					<input type="radio" name="radKeihiKeijyoKbn" value="0" <%=xChkFlg_0%>>計上しない
					<input type="radio" name="radKeihiKeijyoKbn" value="1" <%=xChkFlg_1%>>計上する
				</td>
			</tr>
			<tr>
				<td width="110px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">単価計算区分2</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% If agDataTbl(agintTANKAKBN2,0) = "1" Then 
						xChkFlg_0 = ""
						xChkFlg_1 = "checked"
				   Else
						xChkFlg_0 = "checked"
						xChkFlg_1 = ""
				   End If
				%> 
					<input type="radio" name="radTankaKbn2" value="0" <%=xChkFlg_0%>>部門単位
					<input type="radio" name="radTankaKbn2" value="1" <%=xChkFlg_1%>>店舗単位
				</td>
			</tr>
			<tr>
				<td width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">棚卸理論値使用区分</font></td>
				<td bgcolor="<% = MASTER_TABLE_FIELD %>">
				<% If agDataTbl(agintTANARIRONKBN,0) = "1" Then 
						xChkFlg_0 = ""
						xChkFlg_1 = "checked"
				   Else
						xChkFlg_0 = "checked"
						xChkFlg_1 = ""
				   End If
				%> 
					<input type="radio" name="radTanaRironKbn" value="0" <%=xChkFlg_0%>>使用しない
					<input type="radio" name="radTanaRironKbn" value="1" <%=xChkFlg_1%>>使用する
				</td>
			</tr>
			<%
			'管理者の場合のみ
			If Cstr(Session("ComType")) = CON_ASPIT Then
			%>
				<tr>
					<td width="150px" height="26px" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">部門別売上使用区分</font></td>
					<td bgcolor="<% = MASTER_TABLE_FIELD %>">
					<% If agDataTbl(agintBUMONSIYOUKBN,0) = "1" Then 
							xChkFlg_0 = ""
							xChkFlg_1 = "checked"
					   Else
							xChkFlg_0 = "checked"
							xChkFlg_1 = ""
					   End If
					%> 
						<input type="radio" name="radBumonSiyouKbn" value="0" <%=xChkFlg_0%>>使用しない
						<input type="radio" name="radBumonSiyouKbn" value="1" <%=xChkFlg_1%>>使用する
					</td>
				</tr>
			<%
			End If
			%>
			<%'2013/07/02 add end  by Esaki%>
			</table>
		</form>
		</td>
	</tr>
	</table>
</body>
</html>

<%
End sub
%>


<%
sub asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 1.0.0
'*  機能概要　: 明細データの更新
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'*  　　　　　: 2009/01/21 Rev 9.1.21 棚卸入力改善 by 北原
'*  　　　　　: 2013/07/02 Rev 13.7.2 項目追加対応(アイビー) BY Esaki
'************************************************************************
dim apintRecCont
dim apintMsgCd

	'データベース接続
	call cfConnectDatabase

	'SQL文作成
	xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_在庫ｺﾝﾄﾛｰﾙ WHERE 企業CD = " & Session("wk_ComCD")
	objRS.Open xStr,objConn
	
	if objRS.EOF then
	'新規登録
		xStr = "INSERT INTO M_在庫ｺﾝﾄﾛｰﾙ ("
		xStr = xStr & "企業CD,締年月,単価計算区分,理論在庫表示区分"
		xStr = xStr & ",曜日棚卸区分1,曜日棚卸区分2,曜日棚卸区分3,曜日棚卸区分4,曜日棚卸区分5"
	    xStr = xStr & ",曜日棚卸区分6,曜日棚卸区分7,月末棚卸区分,棚卸日表示区分"
	    xStr = xStr & ",単価単位使用区分,発注単位使用区分,棚卸単位使用区分,調理単位使用区分"
	    xStr = xStr & ",分類別棚卸区分"
'2013/07/02 add sta  by Esaki
		xStr = xStr & ",売上出庫ﾌﾗｸﾞ "
		xStr = xStr & ",経費科目在庫計上区分 "
		xStr = xStr & ",単価計算区分2 "
		xStr = xStr & ",棚卸理論値使用区分 "
		'管理者の場合のみ更新
		If Cstr(Session("ComType")) = CON_ASPIT Then
			xStr = xStr & ",部門別売上使用区分 "
		End If
'2013/07/02 add end  by Esaki
		xStr = xStr & ",ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","

		if Request("selYear") = "NOSELECT" or Request("selMonth") = "NOSELECT" or Request("selYear") = "" Then
			xStr = xStr & "'',"
		else	
			xStr = xStr & "'" & Request("selYear") & "/" & right("00" & Request("selMonth"),2) & "',"
		end if

		xStr = xStr & Request("radTankaKbn") & ","
		xStr = xStr & Request("radRZaikoKbn") & ","
		xStr = xStr & Request("hidYobiTanaKbn1") & ","
		xStr = xStr & Request("hidYobiTanaKbn2") & ","
		xStr = xStr & Request("hidYobiTanaKbn3") & ","
		xStr = xStr & Request("hidYobiTanaKbn4") & ","
		xStr = xStr & Request("hidYobiTanaKbn5") & ","
		xStr = xStr & Request("hidYobiTanaKbn6") & ","
		xStr = xStr & Request("hidYobiTanaKbn7") & ","
		xStr = xStr & Request("radGetsuTanaKbn") & ","
		xStr = xStr & Request("radTanabiKbn") & ","
		xStr = xStr & Request("chkTankaTani") & ","
		xStr = xStr & Request("hidHatyuTani") & ","
		xStr = xStr & Request("hidTanaTani") & ","
		xStr = xStr & Request("hidTyoriTani") & ","
		xStr = xStr & Request("radBunruiTanaKbn") & ","
'2013/07/02 add sta  by Esaki
		xStr = xStr & Request("radUriageSyukkoFlg") & ","
		xStr = xStr & Request("radKeihiKeijyoKbn") & ","
		xStr = xStr & Request("radTankaKbn2") & ","
		xStr = xStr & Request("radTanaRironKbn") & ","
		'管理者の場合のみ更新
		If Cstr(Session("ComType")) = CON_ASPIT Then
			xStr = xStr & Request("radBumonSiyouKbn") & ","
		End If
'2013/07/02 add end  by Esaki
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
		apintMsgCd = 4
	else
	'更新
		xStr = "UPDATE M_在庫ｺﾝﾄﾛｰﾙ SET "
		xStr = xStr & "企業CD = " & Session("wk_ComCD") & ","
		
		if cint(Session("ComType"))=cint(CON_ASPIT) then
			if Request("selYear") = "NOSELECT" or Request("selMonth") = "NOSELECT" or Request("selYear") = "" Then
				xStr = xStr & "締年月 = '',"
			else
				xStr = xStr & "締年月 = '" & Request("selYear") & "/" & right("00" & Request("selMonth"),2) & "',"
			end if
		end if

		xStr = xStr & "単価計算区分 = " & Request("radTankaKbn") & ","
		xStr = xStr & "理論在庫表示区分 = " & Request("radRZaikoKbn") & ","
		xStr = xStr & "曜日棚卸区分1 = " & Request("hidYobiTanaKbn1") & ","
		xStr = xStr & "曜日棚卸区分2 = " & Request("hidYobiTanaKbn2") & ","
		xStr = xStr & "曜日棚卸区分3 = " & Request("hidYobiTanaKbn3") & ","
		xStr = xStr & "曜日棚卸区分4 = " & Request("hidYobiTanaKbn4") & ","
		xStr = xStr & "曜日棚卸区分5 = " & Request("hidYobiTanaKbn5") & ","
		xStr = xStr & "曜日棚卸区分6 = " & Request("hidYobiTanaKbn6") & ","
		xStr = xStr & "曜日棚卸区分7 = " & Request("hidYobiTanaKbn7") & ","
		xStr = xStr & "月末棚卸区分 = " & Request("radGetsuTanaKbn") & ","
		xStr = xStr & "棚卸日表示区分 = " & Request("radTanabiKbn") & ","
		xStr = xStr & "単価単位使用区分 = " & Request("chkTankaTani") & ","
		xStr = xStr & "発注単位使用区分 = " & Request("hidHatyuTani") & ","
		xStr = xStr & "棚卸単位使用区分 = " & Request("hidTanaTani") & ","
		xStr = xStr & "調理単位使用区分 = " & Request("hidTyoriTani") & ","
		xStr = xStr & "分類別棚卸区分 = " & Request("radBunruiTanaKbn") & ","
'2013/07/02 add sta  by Esaki
		xStr = xStr & "売上出庫ﾌﾗｸﾞ = " & Request("radUriageSyukkoFlg") & ","
		xStr = xStr & "経費科目在庫計上区分 = " & Request("radKeihiKeijyoKbn") & ","
		xStr = xStr & "単価計算区分2 = " & Request("radTankaKbn2") & ","
		xStr = xStr & "棚卸理論値使用区分 = " & Request("radTanaRironKbn") & ","
		'管理者の場合のみ更新
		If Cstr(Session("ComType")) = CON_ASPIT Then
			xStr = xStr & "部門別売上使用区分 = " & Request("radBumonSiyouKbn") & ","
		End If
'2013/07/02 add end  by Esaki
		xStr = xStr & "ﾕｰｻﾞID = '" & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '" & cfSetDatetime()  & "'"
		xStr = xStr & " where 企業CD = " & Session("wk_ComCD")	
		apintMsgCd = 6
	end if
	
	objConn.EXECUTE xStr,apintRecCont

	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
		call csInsLog(1,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
		call csOutputLogTxt(Err.Number,"asDataTouroku(meisai.asp):" & Err.Description & "【SQL】" & xStr, "Error", "gmf850")
		call asDisplayMsg(99)
	else'正常終了
		call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if

	'データベース接続解除
	call cfCloseDatabase
	
	call asDisplayMsg(apintMsgCd)

end sub
%>

<%
Sub asMakeYearList()
'************************************************************************
'*  関数名　　: asMakeYearList() 
'*  版数　　　: 1.0.0
'*  機能概要　: 年のリストボックス作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'*  更新履歴　: 2009/01/21 Rev 9.1.21 棚卸入力改善 by 北原
'************************************************************************
Dim apintIdx
%>
<select name=selYear>


<option value="NOSELECT"></option>

<%
For apintIdx = ZAIKO_YEARRANGE to 0 step -1
'For apintIdx = ZAIKO_YEARRANGE - 1 to 0 step -1
%>
	<option value=<%= cint(year(date))-	apintIdx %>
<%
	if cstr(agPhase) = "1"  and isnull(agDataTbl(agintSHIMENENGETSU,0)) = false and trim(agDataTbl(agintSHIMENENGETSU,0)) <> "" then
		if cint(year(date))-apintIdx = cint(left(agDataTbl(agintSHIMENENGETSU,0),4)) then
			Response.Write " selected "
		end if
	end if
%>><%= cint(year(date))-	apintIdx %></option>
<%
Next
%>
</select>
<%
End Sub
%>
<%
Sub asMakeMonthList()
'************************************************************************
'*  関数名　　: asMakeYearList() 
'*  版数　　　: 1.0.0
'*  機能概要　: 年のリストボックス作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'************************************************************************
Dim apintIdx
%>
<select name=selMonth>
<option value="NOSELECT"></option>

<%
For apintIdx = 1 to 12 step 1
%>
	<option value=<%= apintIdx %>
<%
	if cstr(agPhase) = "1" and isnull(agDataTbl(agintSHIMENENGETSU,0)) = false and  trim(agDataTbl(agintSHIMENENGETSU,0)) <> ""  then
		if apintIdx = cint(right(agDataTbl(agintSHIMENENGETSU,0),2)) then
			Response.Write " selected "
		end if
	end if
%>	
	
	><%= apintIdx %></option>
<%
Next
%>
</select>
<%
End Sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 1.0.0
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/11 Rev 1.0.0 新規作成  by J.Yamaguchi
'************************************************************************
Dim apstrMsg

	select case apintMsgCd
	case 4
		apstrMsg = "登録が終了しました"
	case 5
		apstrMsg = "削除が終了しました"
	case 6
		apstrMsg = "更新が終了しました"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select	
	
	%>
	<html>
	<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = Master_StyleSheet %>">
	<script Language="JavaScript">
	<!--
	function CommandRedrawKoushinNG(){
		parent.fraCommand.location.href="command.asp?hidCommandPhase=1";}
	history.forward();
	-->
	</script>
	</head>
	<body onLoad="CommandRedrawKoushinNG();">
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

<script Language="JavaScript">
<!--
function chkCheck(xIndex){
	
	//単価単位・棚卸単位優先の切替
	if (xIndex==0){
		frmKoushin.chkTankaTani[0].checked=true;
		frmKoushin.chkTankaTani[1].checked=false;	
	}else{
		frmKoushin.chkTankaTani[0].checked=false;
		frmKoushin.chkTankaTani[1].checked=true;
	}
}
-->
</script>