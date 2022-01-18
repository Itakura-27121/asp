<%@ Language=VBScript %>
<% Option Explicit 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<%
'************************************************************************
'*  ファイル名  : list.asp
'*  機能概要    : メニュー部門マスタの検索画面を作成
'*  備考        :
'*  更新履歴    : 2001/01/10 Ver 001 版数を001とする  by 山村
'*              : 2011/08/23 Rev 11.8.23 新売上管理対応  by 橋本
'*              : 2012/05/10 Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = MASTER_STYLESHEET %>">
</head>

<script Language="JavaScript">
<!--
//ブラウザの戻るﾎﾞﾀﾝの無効化
history.forward(); 

//検索範囲From＆Toのチェック
function ChkFromTo()
{	

	//全角から半角へ変更(txtFrom)
	<% csToHankaku "document.frmChgPage.txtFrom" %>
	if (document.frmChgPage.txtFrom.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtFrom","コード検索(From)" %>
	}
	//全角から半角へ変更(txtTo)
	<% csToHankaku "document.frmChgPage.txtTo" %>	
	if (document.frmChgPage.txtTo.value != ""){
		<% csChkMenuCd "document.frmChgPage.txtTo","コード検索(To)" %>
	}
	
	//大小比較チェック
	<% csStrcompare "document.frmChgPage.txtFrom","document.frmChgPage.txtTo" %>
	if ((document.frmChgPage.hidYear.value==''&&document.frmChgPage.hidMonth.value==99&&document.frmChgPage.hidDay.value==99)==false){
		//現開始年を全角から半角へ変換
		<% csToHankaku "document.frmChgPage.hidYear" %>
		//現開始年数値チェック
		<% csIsCode "document.frmChgPage.hidYear" %>
		//現開始日チェック
		<%csChkDate "document.frmChgPage.hidYear","document.frmChgPage.hidMonth","document.frmChgPage.hidDay"%>
	}
	
	return true;
}

//メニュー部門データ選択時に業態CDをコマンド画面のフォーム(hidGyotaiCd,hidMenuCd)に送る
function asDataSend(apintGyotaiCd,apintMenuCd)
{
	//明細表示用
	frmMeisai.selGyotaiCd.value = apintGyotaiCd;
	frmMeisai.txtMenuCd.value = apintMenuCd;
}
//表示件数セット
function asSetCookie(apintKensu)
{
	parent.fraCommand.document.frmKensaku.selHyoujiKensuList.value=apintKensu;
	csSetCookie("DefaultKensu",apintKensu);
}


//-->
</script>

<%
	call csSetCookie
	
	Dim aglngFrom				'検索範囲From
	Dim aglngTo					'検索範囲To
	Dim agstrKensakuNm			'検索条件名称
	Dim agstrGyotaiData()		'検索結果データ
	Dim agstrTblData()			'検索結果データ
	Dim aglngRcdNum				'レコードナンバー
	Dim aglngTotalData			'検索データ総数
	Dim agintResultFlg			'検索結果フラグ
	Dim agintHyoujiKensu		'表示件数
	Dim agintGyotaiCd			'業態CD
	Dim aglngKigyoCd			'企業CD
	Dim agintIndex

	Dim agYear
	Dim agMonth
	Dim agDay
	Dim agYoyaku
	Dim NewName
	
	Dim apstrMenuBunruiM1()
	Dim apstrMenuBunruiM2()
	Dim apintMenuBunrui1Cnt
	Dim apintMenuBunrui2Cnt
	Dim aplngBunrui1
	Dim aplngBunrui2
	
	'メイン
	call asMain
	'DB接続解除
	call cfCloseDatabase

	call csSetCookie
	
Sub asMain()
Dim xSql

	'セッションチェック
	if not cfSessionChk then exit sub
	aglngKigyoCd = Session("wk_ComCD")
	
	'表示件数
	agintHyoujiKensu = cint(Request("selHyoujiKensuList"))
	'DB接続
	if Not(cfConnectDatabase) then
		call asDisplayMsg(99)
		exit sub
	end if
	
	'初期検索画面表示
	if Request("hidKensakuHoukou") = "" then			
		
		if Not(afGetMst) then exit sub
			'HTML文作成
		call asEditHTML_GyotaiM

		'HTML文作成
		%>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類1</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id="idBunrui1" name="selMenuBunrui1" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMakeList(apstrMenuBunruiM1,0,1,"NOSELECT",true,apintMenuBunrui1Cnt)%>
				</select></td></tr>				
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">ﾒﾆｭｰ分類2</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="4" id="idBunrui2" name="selMenuBunrui2" style="WIDTH:100%" ALIGN="center" multiple>
<%				call csMakeList(apstrMenuBunruiM2,0,1,"NOSELECT",true,apintMenuBunrui2Cnt)%>
				</select></td></tr>				
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">日付</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<input type ="text" name="hidYear" style="WIDTH: 35px" maxlength="4" value="">年
				<select size="1" name="hidMonth" style="WIDTH: 40px">
					<option value="99" >&nbsp;</option>
	               <%for agintIndex = 1 to 12%>
						 <%if cint(agintIndex) = cint(MONTH(NOW)) then%>
						<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
						<%else%>
						 <option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
						<%end if%>
				   <%next %>
	               </select>月
	            <select size ="1" name="hidDay" style="WIDTH: 40px">
	                 <option value="99">&nbsp;</option>
	               <%for agintIndex = 1 to 31%>
	                 <%if cint(agintIndex) = cint(DAY(NOW)) then%>
						<option value="<%=right("00" & agintIndex,2)%>" ><%=agintIndex %></option>
						<%else%>
						 <option value="<%=right("00" & agintIndex,2)%>"><%=agintIndex %></option>
						<%end if%>
	               <%next %>
	            </select>日
	         </td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">コード</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			<input type="text" name="txtFrom" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right">
			～
			<br>
			<input type="text" name="txtTo" style="HEIGHT: 22px; WIDTH: 110px" maxlength="14" style="text-align:right">
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">名称</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKana" style="HEIGHT: 22px; WIDTH: 120px">＊
			</td>
		</tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">新名称</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
			＊<input type="text" name="txtKanaNew" style="HEIGHT: 22px; WIDTH: 120px">＊
			</td>
		</tr>
	</table>
	<p>
	<input type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px" 
	 onclick=" if (ChkFromTo()){asSetCookie(frmChgPage.selHyoujiKensuList.value);frmChgPage.submit();}" id="button1" name="btnSerch">
	<input type="reset" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id="reset1" name="resClear">
	</form>
	</center>		
		
</body>
</html>

		<%
		exit sub
	end if
		
	'ﾒﾆｭｰCD
	aglngFrom = Request("txtFrom")
'	if aglngFrom="" then
'		aglngFrom = 0
'	end if
	aglngTo = Request("txtTo")
'	if aglngTo="" then
'		aglngTo = 99999999
'	end if
	
	agYear = Request("hidYear")
	agMonth = Request("hidMonth")
	agDay = Request("hidDay")
	
	agYoyaku = Request("hidYear") & "/" & Request("hidMonth") & "/" & Request("hidDay")
	if agYoyaku = "//" then agYoyaku = "9999/99/99"
	if agYoyaku = "/99/99"  then agYoyaku = "9999/99/99"
		
	NewName = Request("txtKanaNew")
	
	'業態CD
'	if Request("selGyotaiList")="NOSELECT" then
'		agintGyotaiCd = ""
'	else
		agintGyotaiCd = Request("selGyotaiList")
'	end if	
	agstrKensakuNm = Request("txtKana")
	
	'Where条件分作成
	xWhere = ""
	if LEFT(agintGyotaiCd,8)<>"NOSELECT" and agintGyotaiCd<>"" then
		xWhere = " AND M_ﾒﾆｭｰ.業態CD IN (" & agintGyotaiCd & ") "
	end if
	
'	if xWhere <> "" then
'		xWhere = xWhere & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= " & aglngFrom & " and M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= " & aglngTo
'	else
'		xWhere = " M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= " & aglngFrom & " and M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= " & aglngTo
'	end if  
	if aglngTo <> "" then
		if aglngFrom <> "" then
			xWhere = xWhere & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & aglngFrom & "' and M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & aglngTo & "' "
		else
			xWhere = xWhere & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD <= '" & aglngTo & "' "
		end if
	else
		if aglngFrom <> "" then
			xWhere = xWhere & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD >= '" & aglngFrom & "' "
		end if
	end if
	
	if agstrKensakuNm <> "" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 LIKE '%" & agstrKensakuNm & "%'" 
	end if
	if NewName <> "" then
		xWhere = xWhere & " AND M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称 LIKE '%" & NewName & "%'" 
	end if
	if agYoyaku <> "9999/99/99" then
		xWhere = xWhere & " AND 終了日 > '" & agYoyaku & "' AND 予約日 <= '" & agYoyaku & "'"
	else
		agYoyaku = "0000/00/00"
	end if
	
	aplngBunrui1=Request("selMenuBunrui1")
	aplngBunrui2=Request("selMenuBunrui2")
	
	'SQL文
	xSql = "SELECT M_ﾒﾆｭｰ.業態CD,M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
	xSql = xSql & ",CASE WHEN 新予約日 <= '" & agYoyaku & "' THEN M_ﾒﾆｭｰ.新ﾒﾆｭｰ名称 ELSE M_ﾒﾆｭｰ.ﾒﾆｭｰ名称 END,M_業態.業態名称 " 
	xSql = xSql & " FROM M_ﾒﾆｭｰ"
	xSql = xSql & " LEFT JOIN M_業態"
	xsql = xSql &   " ON M_ﾒﾆｭｰ.企業CD=M_業態.企業CD"
	xsql = xSql &  " AND M_ﾒﾆｭｰ.業態CD=M_業態.業態CD"
	if LEFT(aplngBunrui1,8)<>"NOSELECT" and aplngBunrui1<>"" then
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=0 "
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_業態単位設定"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_業態単位設定.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_業態単位設定.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_業態単位設定.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=0 AND ﾒﾆｭｰ分類CD IN (" & aplngBunrui1 & ")"
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_KEY単位分類設定.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_KEY単位分類設定.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_KEY単位分類設定.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=1 AND Key区分=2 AND ﾒﾆｭｰ分類CD IN (" & aplngBunrui1 & ")"
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_共通分類"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_共通分類.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_共通分類.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_共通分類.ﾒﾆｭｰCD"
	end if
	if LEFT(aplngBunrui2,8)<>"NOSELECT" and aplngBunrui2<>"" then
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=0 "
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_業態単位設定2"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_業態単位設定2.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_業態単位設定2.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_業態単位設定2.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=0 AND ﾒﾆｭｰ分類CD IN (" & aplngBunrui2 & ")"
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_KEY単位分類設定2"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_KEY単位分類設定2.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_KEY単位分類設定2.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_KEY単位分類設定2.ﾒﾆｭｰCD"
		xSql = xSql & " LEFT JOIN (SELECT 企業CD,KeyCD,ﾒﾆｭｰCD FROM M_ﾒﾆｭｰ分類選択"
		xSql = xSql & "             WHERE 企業CD=" & aglngKigyoCd & " AND ﾒﾆｭｰ分類区分=2 AND Key区分=2 AND ﾒﾆｭｰ分類CD IN (" & aplngBunrui2 & ")"
		xSql = xSql & "             GROUP BY 企業CD,KeyCD,ﾒﾆｭｰCD) WK_共通分類2"
		xSql = xSql & "    ON M_ﾒﾆｭｰ.企業CD=WK_共通分類2.企業CD"
		xSql = xSql & "   AND M_ﾒﾆｭｰ.業態CD=WK_共通分類2.KeyCD" 
		xSql = xSql & "   AND M_ﾒﾆｭｰ.ﾒﾆｭｰCD=WK_共通分類2.ﾒﾆｭｰCD"
	end if

	xSql = xSql & " WHERE M_ﾒﾆｭｰ.企業CD = " & aglngKigyoCd & xWhere 
	xSql = xSql &   " AND M_業態.業態CD=M_ﾒﾆｭｰ.業態CD AND M_業態.企業CD=M_ﾒﾆｭｰ.企業CD" 
	if LEFT(aplngBunrui1,8)<>"NOSELECT" and aplngBunrui1<>"" then
		xSql = xSql &   " AND CASE WHEN WK_業態単位設定.ﾒﾆｭｰCD Is Null THEN WK_共通分類.ﾒﾆｭｰCD ELSE WK_KEY単位分類設定.ﾒﾆｭｰCD END Is Not Null" 
	end if
	if LEFT(aplngBunrui2,8)<>"NOSELECT" and aplngBunrui2<>"" then
		xSql = xSql &   " AND CASE WHEN WK_業態単位設定2.ﾒﾆｭｰCD Is Null THEN WK_共通分類2.ﾒﾆｭｰCD ELSE WK_KEY単位分類設定2.ﾒﾆｭｰCD END Is Not Null" 
	end if
	xSql = xSql & " ORDER BY M_ﾒﾆｭｰ.業態CD,M_ﾒﾆｭｰ.ﾒﾆｭｰCD"
		
	'検索開始レコード位置設定
	aglngRcdNum = Request("hidRcdNumber")
	
	'検索データの取得
	agintResultFlg = cfMkSearchTbl(xSql,Request("hidKensakuHoukou"),CInt(agintHyoujiKensu),aglngRcdNum,aglngTotalData,agstrTblData,false)
	
	select case agintResultFlg
	case SQL_DATA_NONE
	'データ無し処理
		call  asDisplayMsg(10)
	case SQL_DATA_DEL
	'他ユーザからのデータ削除時の処理
		call  asDisplayMsg(20)
	case SQL_NG
	'DBエラー時の処理
		Call csOutputLogTxt(err.number, "asMain(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tmf300")
		call  asDisplayMsg(99)
	case else
	'HTML文作成
		call asEditHTML
	end select
end sub
%>

<%
function afGetMst()
Dim xSql	'SQL

	afGetMst=false
	

	'SQL文
	xSql = "SELECT 業態CD,業態名称 FROM M_業態 WHERE 企業CD = " & aglngKigyoCd 
	xSql = xSql & " ORDER BY 業態CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,aglngTotalData,agstrGyotaiData,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		call asDisplayMsg(1)
		exit function
	case SQL_NG
	'DBエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tmf300")
		call asDisplayMsg(9)
		exit function
	case else
	end select


	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=1" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui1Cnt,apstrMenuBunruiM1,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tmf300")
		call asDisplayMsg(99)
		exit Function
	end select
	'ﾒﾆｭｰ分類
	xSql = " SELECT ﾒﾆｭｰ分類CD,ﾒﾆｭｰ分類名称 FROM M_ﾒﾆｭｰ分類"
	xSql = xSql & " WHERE 企業CD= " & aglngKigyoCd 
	xSql = xSql & "   AND ﾒﾆｭｰ分類区分=2" 
	xSql = xSql & " ORDER BY ﾒﾆｭｰ分類CD"

	'検索データの取得
	select case cfMkArraySearchData(xSql,apintMenuBunrui2Cnt,apstrMenuBunruiM2,false)
	case SQL_DATA_NONE,SQL_DATA_DEL
	case SQL_NG
	'Dbエラー時処理
		Call csOutputLogTxt(err.number, "afGetMst(list.asp):" & err.Description & "【SQL】" & xSql, "Error","tmf300")
		call asDisplayMsg(2)
		exit Function
	end select

	afGetMst=true
	
end function
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: asEditHTML
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'************************************************************************
'HTML作成
Dim apblnNextBtn	'ﾎﾞﾀﾝ制御用
Dim apblnBackBtn	'ﾎﾞﾀﾝ制御用
%>
<BODY>
	<% 
	'ページ判定処理
	select case agintResultFlg
	case BUTTON_NONE
	'初回検索時,残りデータ無しの処理
	case BUTTON_BACK
	'最後のページのときの処理
		apblnNextBtn="disabled"
		apblnBackBtn=""
	case BUTTON_BOTH
	'途中のページのときの処理
		apblnNextBtn=""
		apblnBackBtn=""
	case BUTTON_NEXT
	'最初のページのときの処理
		apblnNextBtn=""
		apblnBackBtn="disabled"
	end select
	
	if agintResultFlg <> BUTTON_NONE then
		%>
		<TABLE WIDTH=100% ALIGN=center BORDER=0 CELLSPACING=0 CELLPADDING=0>
			<TR>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="前のデータ" id=button1 name=button1 <%=apblnBackBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=2;frmChgPage.submit();"></TD>
				<TD NOWRAP align=center height=27px valign=top>
					<INPUT type="button" value="次のデータ" id=button1 name=button1 <%=apblnNextBtn%>
					onclick="frmChgPage.hidKensakuHoukou.value=1;frmChgPage.submit();"></TD></TR>
		</TABLE>
		<%
	end if
	
	'結果表示	
	call asKekkaTbl
		%>
	<FORM action="list.asp" method="post" name="frmChgPage" target="fraList">
		<INPUT type="hidden" name="hidKensakuHoukou">
		<INPUT type="hidden" name="hidRcdNumber" value=<% = aglngRcdNum %>>
		<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>>
		<input type="hidden" name="txtFrom" value=<% = aglngFrom %>>
		<input type="hidden" name="txtTo" value=<% = aglngTo %>>
		<input type="hidden" name="selGyotaiList" value="<% = agintGyotaiCd %>">
		<input type="hidden" name="txtKana" value=<% = agstrKensakuNm %>>
		<INPUT type="hidden" name="hidYear" value=<% = agYear %>>
		<input type="hidden" name="hidMonth" value=<% = agMonth %>>
		<input type="hidden" name="hidDay" value=<% = agDay %>>
		<input type="hidden" name="selMenuBunrui1" value=<% = aplngBunrui1 %>>
		<input type="hidden" name="selMenuBunrui2" value=<% = aplngBunrui2 %>>
		<input type="hidden" name="txtKanaNew" value=<% = NewName %>></FORM>
</BODY>
</HTML>
<%
end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: asKekkaTbl 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/01/10 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apintIndx 
Dim apintGyotaiCd
	%>
	<table WIDTH="230px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr><td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>" height="21px" align="center">
		<font color="white">件数：</font>
		<font color="white"><strong><% = aglngTotalData %></strong></font>
		<font color="white">件（</font>
		<select name="selPage" style="WIDTH: 45px" onchange="MovePage(this.value);">
		<%for apintIndx=1 to (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu)
			if apintIndx = clng(aglngRcdNum)/clng(agintHyoujiKensu)+1 then
				%><option value="<%=apintIndx%>" selected><%=apintIndx%></option><%
			else
				%><option value="<%=apintIndx%>"><%=apintIndx%></option><%
			end if
		next%></select>
		<font color="white"> / <% = (clng(aglngTotalData)+clng(agintHyoujiKensu)-1)\clng(agintHyoujiKensu) %>ページ）
		</font></td></tr>
	</table>
	<!--明細,複写用フォーム(コマンド画面へのデータ引き渡しで使用)-->
	<table WIDTH="230px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="1" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr>
		<td width="27%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">コード</font></td>
		<td width="73%" height="15px" align="center" bgcolor="<% = MASTER_TABLE_TITLE %>"><font color="white">メニュー名称</font></td></tr>
			<form action method="post" name="frmList">
	<%
	apintIndx = 0
	apintGyotaiCd=99999
	Do until apintIndx > ubound(agstrTblData,2) 
		if clng(apintGyotaiCd)<>clng(agstrTblData(0,apintIndx)) then
			apintGyotaiCd=clng(agstrTblData(0,apintIndx))
		%>
		<tr bgcolor="<%=MASTER_TABLE_SUBFIELD%>">
			<td  colspan=2><%=agstrTblData(3,apintIndx)%></td>
		</tr>
		<% else %>	
		<tr bgcolor="<% = MASTER_TABLE_FIELD %>">
			<!--メニューCD-->
			<td align="right">
			<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,'<% = agstrTblData(1,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(1,apintIndx) %></a></td>
			<!--メニュー名称-->
			<td WRAP>
			<%if agstrTblData(2,apintIndx) <> "" then %>
				<a href="javascript:asDataSend(<% = agstrTblData(0,apintIndx)%>,'<% = agstrTblData(1,apintIndx)%>');frmMeisai.submit();"><% = agstrTblData(2,apintIndx) %></a></td>
			<%else%>
				&nbsp;
			<%end if%>
		</tr>
		<%
		 apintIndx = apintIndx + 1
		end if
	Loop
	%>
	</table>
	</form>
<!--明細表示-->
<form action="meisai.asp" method="POST" name="frmMeisai" target="fraMeisai" onsubmit="return false">
	<input type="hidden" name="hidPhase" value="0">
	<input type="hidden" name="selGyotaiCd"> 
	<input type="hidden" name="txtMenuCd">  
</form>

<script Language="JavaScript">
<!--
function MovePage(xNum)
{
	frmChgPage.hidKensakuHoukou.value=1;
	frmChgPage.hidRcdNumber.value=<% = agintHyoujiKensu%> * (xNum - 2);
	frmChgPage.submit();
}
//-->
</script>
	<%
end sub
%>

<%
Sub asEditHTML_GyotaiM()
'************************************************************************
'*  関数名      : asEditHTML_GyotaiM
'*  機能概要    : 業態CD表示HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2001/01/10 Ver 001 版数を001とする  by 山村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Dim apintIndx 
	'検索結果データ表示
	%>
	<center>
	<body onload="document.frmChgPage.selHyoujiKensuList.focus();">
	<form action="list.asp" method="post" name="frmChgPage" target="fraList" onsubmit="return false">
	<input type="hidden" name="hidKensakuHoukou" value="0">
	<input type="hidden" name="hidRcdNumber" value="0">
	<p>
	<table WIDTH="254px" height="20px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
	<tr bgcolor="<% = MASTER_TABLE_TITLE %>">
	<td ALIGN="center"><font color="white">メニュー検索</font></td>
	</tr>
	</table>

	<table WIDTH="254px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor="<% = MASTER_TABLE_BORDERCOLOR %>" bordercolordark="<% = MASTER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = MASTER_TABLE_BORDERCOLORLIGHT %>">
		<tr>
			<td NOWRAP WIDTH="75px" bgcolor="<% = MASTER_TABLE_TITLE %>">
			<font color="white">表示件数</font>
			</td>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="1" id="HyoujiList" name="selHyoujiKensuList" style="WIDTH:45px">
<%	
			for apintIndx=5 to 25 step 5
				if apintIndx=cint(agintHyoujiKensu) then
%>
					<option value="<%=apintIndx%>" selected><%=apintIndx%></option>
<%
				else
%>
					<option value="<%=apintIndx%>"><%=apintIndx%></option>
<%
				end if
			next
%>
				</select>
				<font color="black">件</font></td></tr>
		<tr>
			<td NOWRAP bgcolor="<% = MASTER_TABLE_TITLE %>">
				<font color="white">業態名称</font></td>
			<td NOWRAP align="center" bgcolor="<% = MASTER_TABLE_FIELD %>">
				<select size="5" id="GyotaiList" name="selGyotaiList" style="WIDTH:100%" ALIGN="center">
				<option value="NOSELECT" selected >選択なし </option>
				<%
				apintIndx = 0
				Do until apintIndx > ubound(agstrGyotaiData,2)  
				%>
					<option value="<% = agstrGyotaiData(0,apintIndx) %>"><% = agstrGyotaiData(1,apintIndx) %></option>
				<%		
					 apintIndx = apintIndx + 1
				Loop
				%>
				</select></td></tr>
<%
end sub
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: 無しs
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/03/13 Ver 001 版数を001とする  by 山村
'************************************************************************
Dim apstrMsg
	select case apintMsgCd
	case 1
		apstrMsg = "業態マスタに該当データがありません"
	case 9
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	case 10
		apstrMsg = "検索データはありませんでした"
	case 20
		apstrMsg = "ユーザによりデータが削除されています。<br>検索をやり直してください。"
	case 99
		apstrMsg = "データベースエラー(管理者に問い合わせてください)"
	end select
	
	'HTML作成
	if apintMsgCd < 10 then
%>
		<script language="JavaScript">
		<!--
		function Display_HTML()
		{
			parent.location.href="data_none.asp?xMsg=<%=apstrMsg%>";
		}
		-->
		</script>
		<body onload="Display_HTML();">
		</body>
		</html>
<%	
	else
%>
		<body>
			<center>
			<strong><font color="red"><%=apstrMsg%></font></strong>
			<p>
			<form action="list.asp" method="post" name="frmChgPage" target="fraList">
				<input type="submit" value="検索画面に戻る" id="button1" name="subReturn">
				<input type="hidden" name="selHyoujiKensuList" value=<% = agintHyoujiKensu %>></FORM></center>
		</body>
		</html>
<%
	end if
	
end sub
%>

