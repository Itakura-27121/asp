<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名　  : meisai.asp
'*  版数　　　　　: 0.0.1
'*  機能概要　　　: メイン画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2010/03/04 Ver 001 版数を001とする  by 樋野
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
    Dim agDataTbl_KigL()	'データ保存配列左(M_企業)
    Dim agDataTbl_KigR()	'データ保存配列右(M_企業)
    Dim agDataTbl_Ten()		'データ保存配列(M_店舗)
    Dim agDataTbl_Han()		'データ保存配列(M_店舗判定用)
    Dim agDataTbl_Tyo()		'データ保存配列(M_帳票表示設定)
    Dim agFlg_L				'表示ﾌﾗｸﾞL
    Dim agKbn_L				'表示区分L
    Dim agFlg_R				'表示ﾌﾗｸﾞR
    Dim agKbn_R				'表示区分R
    Dim agRabel_Kig			'企業名称Rラベル
    Dim wk_tenpocd			'店舗CD
    Dim agTyoFlg			'帳票表示設定有無
    
    'メイン
	call asMain
	
sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	select case Request("hidPhase") 
	case "1"
	'更新・新規登録
		if asDataTouroku = false then exit sub
		call asDisplayMsg(1)
	case else
	'初期表示
		'画面表示
		if afDataGet_Ten  = false then exit sub		'M_店舗検索
		if afDataGet_Tyo  = false then exit sub		'M_帳票表示設定検索
		if afDataGet_KigL = false then exit sub		'M_企業検索
		if afDataGet_KigR = false then exit sub		'M_企業検索
		if afDataSet      = false then exit sub		'表示データ編集
		
		call asHTML
	end select

End sub
%>

<%
function afDataGet_Ten()
'************************************************************************
'*  関数名　　: afDataGet_Ten() 
'*  版数　　　: 001
'*  機能概要　: 店舗データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim xTemp
 
    afDataGet_Ten = false

	'SQL文作成
	xStr = "SELECT 店舗名称,店舗区分,FC区分,FCｵｰﾅｰ企業CD,FCｻﾞｰ企業CD,真FC区分 "
	xStr = xStr & "FROM M_店舗 WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND  店舗CD = " & Session("wk_BrcCD")
	
	'データ取得
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_Ten,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_Ten(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_Ten(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	end select
	
	afDataGet_Ten = true
	
end function
%>


<%
function afDataGet_Tyo()
'************************************************************************
'*  関数名　　: afDataGet_Tyo() 
'*  版数　　　: 001
'*  機能概要　: 帳票表示設定データの取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim xTemp
    
    afDataGet_Tyo = false
    
    if agDataTbl_Ten(1,0) = "1" then
		wk_tenpocd = 0
	else
		wk_tenpocd = Session("wk_BrcCD")
	end if

    xStr = "SELECT 表示ﾌﾗｸﾞL,表示名称区分L,表示ﾌﾗｸﾞR,表示名称区分R "
	xStr = xStr & "FROM M_帳票表示設定 WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND  店舗CD = " & wk_tenpocd
    
	Select Case cfMkArraySearchData(xStr,xTemp,agDataTbl_Tyo,true)
	case SQL_SUCCESS				'データ有
		agFlg_L  = agDataTbl_Tyo(0,0)
		agKbn_L  = agDataTbl_Tyo(1,0)
		agFlg_R  = agDataTbl_Tyo(2,0)
		agKbn_R  = agDataTbl_Tyo(3,0)
		agTyoFlg = 0
	case SQL_DATA_NONE				'データ無
		'存在しない場合は、初期値表示
		agFlg_L  = 1
		agKbn_L  = 1
		agFlg_R  = 1
		agKbn_R  = 1
		agTyoFlg = 1
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_Tyo(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	end select
	
    afDataGet_Tyo = true

end function
%>

<%
function afDataGet_KigL()
'************************************************************************
'*  関数名　　: afDataGet_KigL() 
'*  版数　　　: 001
'*  機能概要　: 企業データ左の取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim xTemp
    Dim aplngKigyoCD			'企業CD
	Dim aplngTenpoCD			'店舗CD

    afDataGet_KigL = false
    
    '企業名左取得
    Select Case Session("PROCID")
    case "GMFG90"	'★ 通常企業 ★
        if agDataTbl_Ten(1,0) = "1" then			'本部
			aplngKigyoCD = Session("wk_ComCD")
		else										'店舗
			if agDataTbl_Ten(3,0) = "0"	then		'オーナー企業無
				aplngKigyoCD = Session("wk_ComCD")		
			else									'オーナー企業有
				aplngKigyoCD = agDataTbl_Ten(3,0)
			end if
		end if
	case "GMFG91","GMFG92"	'★ ｼﾞｰ/ｻﾞｰ企業 ★
		aplngKigyoCD = Session("wk_ComCD")
	end select
    
    xStr = "SELECT 企業名称,企業略称"
    xStr = xStr & " FROM M_企業 WHERE 企業CD=" & aplngKigyoCD
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_KigL,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_KigL(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_KigL(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	end select

	afDataGet_KigL = true

end function
%>

<%
function afDataGet_KigR()
'************************************************************************
'*  関数名　　: afDataGet_KigR() 
'*  版数　　　: 001
'*  機能概要　: 企業データ右の取得
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim xTemp
    Dim aplngKigyoCD			'企業CD
	Dim aplngTenpoCD			'店舗CD

    afDataGet_KigR = false
    
 	'企業名右取得	
 	Select Case Session("PROCID")
 	case "GMFG90"	'★ 通常企業 ★
		if agDataTbl_Ten(1,0) = "1" then			'本部
			aplngKigyoCD = Session("wk_ComCD")
		else										'店舗
			if agDataTbl_Ten(3,0) =  "0" then				'オーナー企業無
				if agDataTbl_Ten(4,0) = "0"  then			'ザー企業無
					aplngKigyoCD = Session("wk_ComCD")
				else										'ザー企業有
					aplngKigyoCD = agDataTbl_Ten(4,0)		
					agRabel_Kig = "企業名(R):"
				end if			
			else									'オーナー企業有
				aplngKigyoCD = Session("wk_ComCD")
			end if
		end if
	case "GMFG91","GMFG92"	'★ ｼﾞｰ/ｻﾞｰ企業 ★
		aplngKigyoCD = Session("wk_ComCD")
	end select
     
	xStr = "SELECT 企業名称,企業略称"
	xStr = xStr & " FROM M_企業 WHERE 企業CD=" & aplngKigyoCD
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_KigR,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_KigR(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
		exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataGet_KigR(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
		exit function
	end select
	
	afDataGet_KigR = true

end function
%>

<%
function afDataSet()
'************************************************************************
'*  関数名　　: afDataGet() 
'*  版数　　　: 001
'*  機能概要　: 表示データの編集
'*  引数　　　: 無し
'*  戻り値　　: true:正常終了,false:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim xTemp
    Dim xIdx
    Dim dispflg
    
    afDataSet = false
    
 	'SQL文作成
	xStr = "SELECT 店舗名称,店舗区分,FC区分,FCｵｰﾅｰ企業CD,FCｻﾞｰ企業CD,真FC区分 "
	xStr = xStr & "FROM M_店舗 WHERE 企業CD = " & Session("wk_ComCD")
		
	'データ取得
	select case cfMkArraySearchData(xStr,xTemp,agDataTbl_Han,true)
	case SQL_SUCCESS
	case SQL_DATA_NONE
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataSet(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	case SQL_NG
	'エラー
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "afDataSet(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
	    exit function
	end select   
    
    if agDataTbl_Ten(1,0) = "1" then						'本部ﾛｸﾞｲﾝのときは、同じ企業ｺｰﾄﾞ
	    dispflg = 0											'全店分のデータより判定する
		for xIdx=0 to ubound(agDataTbl_Han,2)
			if agDataTbl_Han(3,xIdx) = "0" then
				if agDataTbl_Han(4,xIdx) = "0" then
				else
					dispflg = 1
				end if
			else
				dispflg = 1
			end if
		next
	end if
    
 	'企業名右編集
	agRabel_Kig = "企業名(R)："
	select case SESSION("PROCID")							'★ 通常企業 ★
	case "GMFG90"
		if agDataTbl_Ten(1,0) = "1" then					'本部
			if dispflg = "0" then							'オーナー企業、ザー企業無
				agDataTbl_KigR(1,0) = ""					
				agRabel_Kig = ""
				agFlg_R = 2									'表示無
			else											'ザー企業有
				agRabel_Kig = "企業名＊："
			end if
		else												'店舗
			if agDataTbl_Ten(3,0) = "0" then				'オーナー企業無
				if agDataTbl_Ten(4,0) = "0" then			'ザー企業無
					agDataTbl_KigR(0,0) = ""					
					agDataTbl_KigR(1,0) = ""					
					agRabel_Kig = ""
					agFlg_R = 2								'表示無
				else										'ザー企業有
				end if
			end if
		end if
	case "GMFG91"											'★ ｼﾞｰ企業 ★
		agRabel_Kig = "企業名(R)："
		agDataTbl_KigR(0,0) = "FCｻﾞｰ企業名（正式名称）"
		agDataTbl_KigR(1,0) = "FCｻﾞｰ企業名（略称）"	
	case "GMFG92"											'★ ｻﾞｰ企業 ★
		agRabel_Kig = "企業名(E)："							
		agDataTbl_KigR(0,0) = "FCｼﾞｰ企業名（正式名称）"
		agDataTbl_KigR(1,0) = "FCｼﾞｰ企業名（略称）"	
	end select	
	
	afDataSet = true

end function
%>

<%
Sub asHTML()
'************************************************************************
'*  関数名　　: Sub asHTML() 
'*  版数　　　: 001
'*  機能概要　: HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
'HTML作成
Dim i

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
</SCRIPT>
</head>

<body>
<form action="meisai.asp" method="post" name="frmMeisai" target="fraMeisai" onsubmit="return false" >
	<input type="hidden" name="hidPhase" value="1">
	<table height="100%" width="100%" valign="middle" align=center><tr><td>
	
	<table width="90%" align=center valign="middle" cellspacing="0" cellpadding="15" border="15" bordercolor="lightgrey" rules="none">
		<tr height="60px" bgcolor=<% = "white" %>>
			<td nowrap width="10%" align="right" valign="top"><font color="black">企業名</font></td>
			<td nowrap width="40%" align="left" valign="top">	
				<font color="black">
				<%'左側表示%>
					<%select case agFlg_L%>
					<%'表示無%>
					<%case "0"%>
						<input type="radio"  name="hidDispFlgL" value="1" checked> （表示無）</input><br>
						<input type="radio"  name="hidDispFlgL" value="2"><% =agDataTbl_KigL(1,0) %></input><br>
						<input type="radio"  name="hidDispFlgL" value="3"><% =agDataTbl_KigL(0,0) %></input><br>
					<%'選択有%>
					<%case "1"%>			
						<%select case agKbn_L%>
						<%'正式名称%>
						<%case "0"%>
							<input type="radio"  name="hidDispFlgL" value="1"> （表示無）</input><br>
							<input type="radio"  name="hidDispFlgL" value="2"><% =agDataTbl_KigL(1,0) %></input><br>
							<input type="radio"  name="hidDispFlgL" value="3" checked><% =agDataTbl_KigL(0,0) %></input><br>
						<%'企業略称%>
						<%case else%>
		 					<input type="radio"  name="hidDispFlgL" value="1"> （表示無） </input><br>
							<input type="radio"  name="hidDispFlgL" value="2" checked><% =agDataTbl_KigL(1,0) %></input><br>
							<input type="radio"  name="hidDispFlgL" value="3"><% =agDataTbl_KigL(0,0) %></input><br>
						<%end select%>
					<%end select%>
				</font>
			</td>
			<td nowrap width="10%" align="right" valign="top"><font color="black"><% =agRabel_Kig%></font></td>	
			</td>
			<td nowrap width="60%" align="left" valign="top">	
				<font color="black">
				<%'右側表示%>
					<%select case agFlg_R%>
					<%'表示無%>
					<%case "0"%>
						<input type="radio"  name="hidDispFlgR" value="1" checked> （表示無） </input><br>
						<input type="radio"  name="hidDispFlgR" value="2"><% =agDataTbl_KigR(1,0) %></input><br>
						<input type="radio"  name="hidDispFlgR" value="3"><% =agDataTbl_KigR(0,0) %></input><br>
					<%'選択有%>
					<%case "1"%>			
						<%select case agKbn_R%>
						<%'正式名称%>
						<%case "0"%>
							<input type="radio"  name="hidDispFlgR" value="1"> （表示無） </input><br>
							<input type="radio"  name="hidDispFlgR" value="2"><% =agDataTbl_KigR(1,0) %></input><br>
							<input type="radio"  name="hidDispFlgR" value="3" checked><% =agDataTbl_KigR(0,0) %></input><br>
						<%'企業略称%>
						<%case else%>
							<input type="radio"  name="hidDispFlgR" value="1"> （表示無） </input><br>
							<input type="radio"  name="hidDispFlgR" value="2" checked><% =agDataTbl_KigR(1,0) %></input><br>
							<input type="radio"  name="hidDispFlgR" value="3"><% =agDataTbl_KigR(0,0) %></input><br>
						<%end select%>
					<%case "2"%>			
					<%'表示無%>
					<%end select%>
				</font>
			</td>
		</tr>
		<%'本部ﾛｸﾞｲﾝ%>
		<%if SESSION("PROCID") = "GMFG90"  then%>
			<%if agFlg_R <> "2" then%>	
				<%if agDataTbl_Ten(1,0) = "1" then%>
					<tr height="80px"bgcolor=<% = "white" %>>
						<td width="10%"></td>
						<td width="40%"></td>
						<td colspan="2" width="50%"  align="left" valign="top">
							<font color="red">
								注）店舗ﾛｸﾞｲﾝ時に有効<br>
								Fcｵｰﾅｰ設定がある店舗でﾛｸﾞｲﾝ時は、<br>
								こちらに表示されます
							</font>
						</td>
					</tr>
				<%end if%>
			<%end if%>
		<%end if%>
	
	</table>
	<table cellspacing="0" cellpadding="0" border="0" align="center">
		<tr height="20px">
			<td width="270px">
			</td>
		</tr>
		<tr height="20px">
			<td width="85px">
				<input type="button" value="登録" name="txt" style="HEIGHT: 23px; WIDTH: 85px" 
					   onclick= "frmMeisai.hidPhase.value=1; frmMeisai.submit();" id="button1" name="button1">
			</td>
			<td width="100px">
			
			
			</td>
			<td width="85px">
				<input type="reset" value="入力リセット" style="HEIGHT: 23px; WIDTH: 85px" id="reset1" name="reset1">
			</td>
		</tr>
	</table>
	
	</td></tr></table>
</form>
</body>
</html>
<%
End sub
%>

<%
function asDataTouroku()
'************************************************************************
'*  関数名　　: asDataTouroku() 
'*  版数　　　: 001
'*  機能概要　: データ更新
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim apintRecCont
    Dim apintMsgCd
    
    asDataTouroku = false

    '帳票表示設定マスタ更新
    if asDataTouroku_Tyo = false then
        exit function
    end if    
    
	'データベース接続解除
	call cfCloseDatabase
	 
	asDataTouroku = true 
	
end function
%>

<%
function asDataTouroku_Tyo()
'************************************************************************
'*  関数名　　: function asDataTouroku_Tyo() 
'*  版数　　　: 001
'*  機能概要　: データ更新(帳票表示設定)
'*  引数　　　: 無し
'*  戻り値　　: True:正常終了,False:異常終了
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim apintRecCont
    Dim agintLeftName		'左側
	Dim agintRightName		'右側
	Dim agintFlg_L			'表示ﾌﾗｸﾞL
	Dim agintKbn_L			'表示区分L
	Dim agintFlg_R			'表示ﾌﾗｸﾞR
	Dim agintKbn_R			'表示区分R
	Dim xTemp
	
    asDataTouroku_Tyo = false
    
on error resume next   

	if afDataGet_Ten  = false then exit function		'M_店舗検索
	if afDataGet_Tyo  = false then exit function		'M_帳票表示設定検索
	if afDataGet_KigL = false then exit function		'M_企業検索左
	if afDataGet_KigR = false then exit function		'M_企業検索右
	if afDataSet      = false then exit function		'表示データ編集
	
	agintLeftName  = Request("hidDispFlgL")		'左側
	agintRightName = Request("hidDispFlgR")		'右側
	
	
	'項目設定左側
	select case agintLeftName
	case "1"							'表示無
		agintFlg_L = 0
		agintKbn_L = 1
	case "2"							'企業略称選択
		agintFlg_L = 1
		agintKbn_L = 1
	case "3"							'企業名称選択
		agintFlg_L = 1
		agintKbn_L = 0
	case else
	end select
	
	'項目設定右側
	select case agintRightName
	case "1"							'表示無
		agintFlg_R = 0
		agintKbn_R = 1
	case "2"							'企業略称選択
		agintFlg_R = 1
		agintKbn_R = 1
	case "3"							'企業名称選択
		agintFlg_R = 1
		agintKbn_R = 0
	case else 
		if agFlg_R = 2 then				'右側表示不要時
			agintFlg_R = 1
			agintKbn_R = 1		
		end if
	end select
	
	
	'データベース接続
  	call cfConnectDatabase

    xStr = "SELECT 企業CD "
	xStr = xStr & "FROM M_帳票表示設定 WHERE 企業CD = " & Session("wk_ComCD")
	xStr = xStr & " AND  店舗CD = " & wk_tenpocd
	objRS.Open xStr,objConn,3,3

			
	if objRS.EOF then
	'新規登録
 		objRS.Close
		xStr = "INSERT INTO M_帳票表示設定 ("
		xStr = xStr & "企業CD,店舗CD,表示ﾌﾗｸﾞL,表示名称区分L,表示ﾌﾗｸﾞR,表示名称区分R,"
		xStr = xStr & "ﾕｰｻﾞID,更新日付"
		xStr = xStr & ") VALUES ("
		xStr = xStr & Session("wk_ComCD") & ","
		xStr = xStr & wk_tenpocd & ","
		xStr = xStr & agintFlg_L & ","
		xStr = xStr & agintKbn_L & ","
		xStr = xStr & agintFlg_R & ","
		xStr = xStr & agintKbn_R & ","
		xStr = xStr & "'" & Session("LogonID") & "',"
		xStr = xStr & "'" & cfSetDateTime() & "')"
	else
	'更新
 		objRS.Close
		xStr = "UPDATE M_帳票表示設定 SET "
		xStr = xStr & "表示ﾌﾗｸﾞL = "     & agintFlg_L & ","
		xStr = xStr & "表示名称区分L = " & agintKbn_L & ","
		xStr = xStr & "表示ﾌﾗｸﾞR = "     & agintFlg_R & ","
		xStr = xStr & "表示名称区分R = " & agintKbn_R & ","
		xStr = xStr & "ﾕｰｻﾞID = '"       & Session("LogonID")  & "',"
		xStr = xStr & "更新日付 = '"     & cfSetDatetime()  & "'"
		xStr = xStr & " WHERE 企業CD = " & Session("wk_ComCD")	
		xStr = xStr & " AND 店舗CD = "   & wk_tenpocd
	end if
	
	objConn.EXECUTE xStr,apintRecCont
	if err<>0 then
	'ﾒｯｾｰｼﾞ表示
			'ｴﾗｰﾛｸﾞ
		objConn.RollbackTrans	'ロールバック
		call asDisplayMsg(99)
		call csOutputLogTxt(err.number, "asDataTouroku_Tyo(meisai.asp):" & err.Description & "【SQL】" & xStr, "Error","gmfg90")		
		exit function
	else
		call csInsLog(1,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	end if
	
	objRS.Close
	
	asDataTouroku_Tyo = true
	
end function
%>

<%
Sub asDisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名　　: asDisplayMsg() 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数　　　: apintMsgCd:ﾒｯｾｰｼﾞCD
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/03/04 Ver 1.0.0 版数を001とする  by 樋野
'************************************************************************
    Dim apstrMsg

	select case apintMsgCd
	case 1
		apstrMsg = "登録が完了しました"
	case 99
		apstrMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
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





