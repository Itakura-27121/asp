<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' ?^?C?g??  ?F???o?i?f?|?A?j
' ?t?@?C?????FKEIShosai.asp
' ?????a?e  ?F?U?×?a?E?d?\?|?・?e
' ?o?l      ?F 
' ???i??    ?FAll Rights Reserved. Copyright (C) 2001 ?u?{???j?V?X???R?i?D
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->
<!-- #include file="./Adovbs.inc" -->

<!-- この行はＡＰ生成ウィザードで作成される -->
<%
Session("conTitle")                 = 1
Session("conKaitoukigen")           = 2
Session("conNaiyou")                = 3
Session("conToukoushaMeishou")      = 4
Session("conmailAddress")           = 5
Session("conToukoubi")              = 6
Session("conToukouNO")              = 7
Session("conFileMei1")              = 8
Session("conFileMei1K")             = 9

MyAppSubID = "KEI"
MyAppSubID_ENQ = "KEI"
Session("AppSubID") = MyAppSubID					'メッセージ削除後の戻り先に使用
MyAppDirectory = "KEI"						'XXXに一覧表示があるディレクトリをセット
Session("AppDirectory") = MyAppDirectory
Session("ENQID") = MyAppSubID_ENQ
Application(MyAppSubID_ENQ & "ShuseiURL") = MyAppSubID_ENQ & "01Shusei.asp"

MyAppSubName = "掲示板"
TitleStringFontColor = ""							'ﾍﾟｰｼﾞﾀｲﾄﾙ色
TitleStringFontSize = ""							'ﾍﾟｰｼﾞﾀｲﾄﾙｻｲｽﾞ
ShosaiTableBorder = "0"								'詳細表示<TABLE>（Border）
' %CUSTOMIZE 2(1)%
ShosaiTableAlign = "center"							'詳細表示<TABLE>（Align）
ShosaiTableCellpadding = "3"						'詳細表示<TABLE>（Cellpadding）
ChildTableStripe = "1"								'明細リスト<TABLE>（縞縞にする）
' %CUSTOMIZE 3(6)%
ChildTableStringAlign = "center"					'明細リスト<TABLE>（各セルの横位置）
' %CUSTOMIZE 3(4)%
ChildTableHeaderBackgroundColor= "PaleGoldenrod"	'明細リスト<TABLE>（列ﾀｲﾄﾙの背景色）
' %CUSTOMIZE 3(5)%

ChildTableStripeColor1 = "#ffe4b5"					'明細リスト<TABLE>（縞縞の色１）
ChildTableStripeColor2 = "#fafad2"			        '明細リスト<TABLE>（縞縞の色２）
ChildTableStripeColor3 = "#fafac5"			        '明細リスト<TABLE>（縞縞の色３）

' 新規追加ASP名の設定
Application(MyAppSubID & "KaitouURL") = "KEIKaitou.asp"
Application(MyAppSubID & "KaitouAfterURL") = "KEIKaitouAfter.asp"
Session("KaitouFlag") = "OK"

' 権限ﾁｪｯｸ用
MyContentID = "KEI"
ErrDBConnection = "EACC002"

' ﾌﾗｸﾞの設定
Session("DateFlag") = "OK"			' 日付ﾁｪｯｸﾌﾗｸﾞ
Session("HisuuFlag") = "OK"			' 必須入力ﾁｪｯｸﾌﾗｸﾞ
Session("MaxLenFlag") = "OK"		' 最大文字数ﾁｪｯｸﾌﾗｸﾞ(ﾃｷｽﾄｴﾘｱ)
Session("AreaFlag") = "OK"		    ' 範囲ﾁｪｯｸﾌﾗｸﾞ
Session("NumericFlag") = "OK"
Session("HisuuDateFlag") = "OK"		'日付入力ﾁｪｯｸﾌﾗｸﾞ
Session("KeikaDate") = "OK"			'経過ﾁｪｯｸﾌﾗｸﾞ

%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<title><%= Session("LinkType") %></title>
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">

<script LANGUAGE="JavaScript">
<!--
// 削除確認
function del_kakunin() {
	flag = confirm("削除してもよろしいですか？");
	if (flag == true){
	    with (window.document.mainForm)
		{
			action = "KEIDel.asp";
	        encoding = "application/x-www-form-urlencoded";
		    method = "post";
			submit();
	    }
		return;		
	}
}

// 戻る処理
function Modoru(url){
    with (window.document.mainForm)
	{
		action = "../"+url;
        encoding = "application/x-www-form-urlencoded";
	    method = "post";
		submit();
    }
	return;		
}


// 削除確認(回答)
function del_kaitou(myRenban) {
	flag = confirm("削除してもよろしいですか？");
	if (flag == true){
	    with (window.document.mainForm)
		{
			action = "KEIKaitouDel.asp?Renban=" + myRenban;
	        encoding = "application/x-www-form-urlencoded";
		    method = "post";
			submit();
	    }
		return true;		
	} else {
	    return false;		
	}
}
// 修正処理(回答）
function shusei_kaitou(myRenban,myshimei) {
    with (window.document.mainForm)
	{
		action = "KEIKaitou.asp?Renban=" + myRenban + "&shimei=" + myshimei;
        encoding = "application/x-www-form-urlencoded";
	    method = "post";
		submit();
    }
	return true;		
}
-->
</script>

</head>
<body style="margin:0px;">
<%
	
	' ネットワークドライブ接続　追加　2003/03/04  S

Dim WshNetwork		'ネットワークドライブオブジェクト
Dim agstrDriveName
'CONST LOAD_DRIVE = "O:"
'CONST LOAD_NETWORKPATH = "\\fs1\ftpdata"
'CONST LOAD_USER = "f-aspit\administrator"
'CONST LOAD_PASSWORD = "aspitadmin"
CONST LOAD_DRIVE = "O:"
CONST LOAD_NETWORKPATH = "\\tohosv\ftpdata"
CONST LOAD_USER = "tohosv\administrator"
CONST LOAD_PASSWORD = "aspit"

	Session("UploadFileSavePath") = "O:\KEI\FILE"
'	Session("UploadFileSavePath") = "O:\test\KEI\FILE"
	
	if BuildTestDirectory = true then 
		'call asDisplayMsg("送信に失敗しました")
		'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
	end if
	
	' ネットワークドライブ接続　追加　2003/03/04  E
	
	on error resume next

	ErrDBConnection = "E02001"			'DBｱｸｾｽｴﾗｰ
    ErrDBConnection = "E001007"          'DBｱｸｾｽｴﾗｰ
    
	'-----------------------
	' ﾘﾝｸﾎﾞﾀﾝ作成(次へ/前へ)
	'-----------------------
	ShosaiItem = Request.QueryString("code")
	if ShosaiItem <> "" then
		Session("ShosaiItemKey") = ShosaiItem
	end if
	sql = Session("sql_download")

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

	if rs.EOF then
		rs.close
		set rs = nothing 
		
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	
		Session("MessageFLG") = "ITI"
		Response.Redirect "../MessageCom.asp"
	end if
	
	if err.Number <> 0 then
		Session("ErrorNumber") = err.Number
		Session("ErrorDescription") = err.Description
		Session("ErrorSQL") = sql
		rs.close
		set rs = nothing
		
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
	
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if

	ShosaiN = rs.recordcount
	rs.movefirst
	ShosaiCount = 1
	do while not rs.eof
		if trim(Session("ShosaiItemKey")) = trim(rs.fields(Application(MyAppSubID & "DataTableKey"))) then
			exit do
		end if
		ShosaiCount = ShosaiCount + 1
		rs.movenext
	loop

	ShosaiPageNow = Request.QueryString("ShosaiPage")
	select case  ShosaiPageNow
	    case "After"
			rs.moveprevious
			ShosaiCount = ShosaiCount - 1
		case "Before"
			rs.movenext
			ShosaiCount = ShosaiCount + 1
		case else
	end select
	Session("ShosaiItemKey") = trim(rs.fields(Application(MyAppSubID & "DataTableKey")))
	Session("EtsuranFlag") = trim(rs.fields("閲覧ﾌﾗｸﾞ"))

	'' 新着情報・ニュース一覧から表示する場合
	if Session("Whatsnew") <> "" then
		rs.movefirst
		SCount = 1
		''' 前のページのURL取得
		if (ShosaiCount - 1) >= 1 then
			do while not rs.eof
				if (ShosaiCount - 1) = SCount then
					AfterIrl = rs.fields("TitleURL")
					exit do
				end if
				SCount = SCount + 1
				rs.movenext
			loop
		end if

		''' 次のページのURL取得
		if (ShosaiCount + 1) <= ShosaiN then
			do while not rs.eof
				if (ShosaiCount + 1) = SCount then
					BeforeUrl = rs.fields("TitleURL")
					exit do
				end if
				SCount = SCount + 1
				rs.movenext
			loop
		end if
				
	end if

	rs.close
	set rs = nothing 
%>     <!-- #include file="./ShosaiKengen.inc" -->  <%

	'==============
	' 詳細一覧作成
	'==============
	Dim MyShosaiItemN
	MyShosaiItemN = cint(Application(MyAppSubID & "ShosaiItemN"))

	ReDim MyShosaiLabel(MyShosaiItemN)
	ReDim MyShosaiValue(MyShosaiItemN)
	ReDim MyShosaiImage(MyShosaiItemN)
sql = "SELECT DISTINCT M_掲示板新規.*, ISNULL([M_ユーザ].企業名称, '全企業') AS 対象企業名称 " & _
      " FROM " & Application(MyAppSubID & "DataTableName") & _
      " LEFT OUTER JOIN M_ユーザ ON M_掲示板新規.対象企業CD = [M_ユーザ].企業CD " & _
      " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'"
'	sql = "select * from " & Application(MyAppSubID & "DataTableName") & _
'		  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'"
		  

	set rs = server.createobject("adodb.recordset")
	rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

	'選択レコードが削除されている場合はエラー表示を行う
	if rs.eof then
		rs.close
		set rs = nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		Session("MessageFLG") = "ITI"
		Response.Redirect "../MessageCom.asp"
	end if
	
	if err.Number <> 0 then
		Session("ErrorNumber") = err.Number
		Session("ErrorDescription") = err.Description
		Session("ErrorSQL") = sql
		rs.close
		set rs = nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		Session("ErrorID") = ErrDBConnection
		Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
	end if 

	rs.movefirst
	do while (not rs.eof)
		for i = 1 to Application(MyAppSubID & "ShosaiItemN")
			ItemID = Application(MyAppSubID & "ShosaiItemID" & i)
			ItemValue = ""
			ItemValue = rs.fields(ItemID)

			if Application(MyAppSubID & "ShosaiImageFlg" & i) <> "" then

				if len(ItemValue) > 0 then 
					kakuchoushi = right(trim(ItemValue),len(trim(ItemValue)) - inStr(trim(ItemValue),"."))
					if (strcomp(kakuchoushi,"gif",vbTextCompare) = 0) or (strcomp(kakuchoushi,"bmp",vbTextCompare) = 0) or (strcomp(kakuchoushi,"jpg",vbTextCompare) = 0) or (strcomp(kakuchoushi,"jpeg",vbTextCompare) = 0) then
	                    MyShosaiImage(i) = "IMG"
	                else
	                    MyShosaiImage(i) = "A"
	                end if
				else
				end if
				wItemValue = trim(ItemValue)
			else
				' ﾌｫｰﾏｯﾄ変換（ｶﾝﾏ編集、日付編集）
				if Application(MyAppSubID & "ShosaiFormat" & i) <> ""	then
					set objFormat = Server.CreateObject("EBCheck.EBComFormat")
					objFormat.Value = ItemValue
					objFormat.VarType = VarType(ItemValue)
					objFormat.FormatJoken = Application(MyAppSubID & "ShosaiFormat" & i)

					ValueChange = ""
					ValueChange = objFormat.FormatChange
					if ValueChange <> "" then
						ItemValue = ValueChange
					end if
				end if

				wMoji = funDivide(ItemValue)
				wItemValue = ""
				if i = Session("conNaiyou") then
					if wMoji = "" then
						wMoji = "<BR>"
					end if
				end if
				do while wMoji <> ""
					if i = Session("conNaiyou") then
						if wMoji = "<BR>" then
							wItemValue = wItemValue & wMoji
						else
							wItemValue = wItemValue & wMoji & "<BR>"
						end if
					else
						wItemValue = wItemValue & wMoji
					end if
					wMoji = funDivide(ItemValue)
				loop

			end if
			MyShosaiLabel(i) = Application(MyAppSubID & "ShosaiItemName" & i)
			MyShosaiValue(i) = wItemValue
		next

		wComCD = rs.fields("企業CD")
		wBrcCD = rs.fields("店舗CD")

		toukoutaishou = rs.fields("対象企業名称")

		rs.movenext
	loop
	rs.close

	Session("MyShosaiValue") = MyShosaiValue
	Session("MyShosaiImage") = MyShosaiImage
%>      
<table cellspacing="0" cellpadding="0" border="0">
    <tr>
    <% if Session("LinkType") = "本部からのお知らせ" then %>
      <td align="left" valign="top"><img src="../Image/header/KEI-HO-S.gif" border="0" WIDTH="776" HEIGHT="55"></td>
    <% elseif Session("LinkType") = "外食企業様からの問い合わせ" then %>
      <td align="left" valign="top"><img src="../Image/header/KEI-GA-S.gif" border="0" WIDTH="776" HEIGHT="55"></td>
    <% elseif Session("LinkType") = "取引先様への問い合わせ" then %>
      <td align="left" valign="top"><img src="../Image/header/KEI-TO-S.gif" border="0" WIDTH="776" HEIGHT="55"></td>
    <% elseif Session("LinkType") = "取引先様からのお知らせ" then %>
      <td align="left" valign="top"><img src="../Image/header/OSI-TO-S.gif" border="0" WIDTH="776" HEIGHT="55"></td>      
    <% elseif Session("LinkType") = "外食企業様へのお知らせ" then %>
      <td align="left" valign="top"><img src="../Image/header/OSI-GA-S.gif" border="0" WIDTH="776" HEIGHT="55"></td>
    <% end if %>
    </tr><tr><td>&nbsp;</td></tr>
    <tr>
      <td align="left">
        <table width="750" border="0" cellspacing="0" cellpadding="0">
          <tr>
            <td width="15%" align="center">
			  <form action="<%= Application("portal") %>" method="post">
			  <input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
			  </form>
			</td>
			<td width="85%"></td>
		  </tr>
	    </table>
	  </td>
	</tr>
	<tr>
	  <td>
	    <table border="0" align="left">
	      <tr>
	        <td align="right" width="110"><font color="#993366">投稿者&nbsp;</font></td>
			   <% mail = Session("MyShosaiValue")(Session("conmailAddress")) %>
			   <% if mail = "" then  %>
					<td width="400"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoushaMeishou")) %> </font></td>
			   <% else %>
					<td width="400"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoushaMeishou")) %> <br>&lt;<a href="mailto:<%= Session("MyShosaiValue")(Session("conmailAddress")) %>"><%= Session("MyShosaiValue")(Session("conmailAddress")) %></a>&gt;</font></td>
			   <% end if %>
				    <td align="left" width="50"><font color="#993366">投稿日</font></td>
					<td width="190"><font color="#993366"><%= Session("MyShosaiValue")(Session("conToukoubi")) %></font></td>
		  </tr>
		</table>
	  </td>
	</tr>
	<tr>
	  <td>
		<table width="750" border="0" height="27">
		<tr valign="top">
			<td width="15%" align="center">
				<input type="image" src="../Image/button/back.gif" name="back" value="戻る" onClick="Modoru('<%=  "./KEI/" & Application(MyAppSubID & "IchiranURL") & "?AddPage=" & Session("IchiranPageNow")%>')" WIDTH="85" HEIGHT="27">
			</td>
		    <td width="15%" align="center">
			<% if Session("ComAuthority") = 2 or Session("ComAuthority") = 3 then %>
				<form action="<%= Application(MyAppSubID & "KaitouURL") %>" method="post" id="form2" name="form2">
					<input type="image" name="Kaitou" value="回答する" src="../Image/button/kaitou.gif" WIDTH="85" HEIGHT="27">
				</form>
			<% end if %>
			</td>

			<td width="40%" align="center">
			  <table width="100%" height="26" cellpadding="0" cellspacing="0" border="0">
				<tr>
				  <td width="45%" align="right">
				  <%
					if ShosaiCount <> ShosaiN then
				  %>
						<a href="<%=Application(MyAppSubID & "ShosaiURL")%>?ShosaiPage=Before" border="0"><img src="../Image/button/front.gif" border="0" WIDTH="85" HEIGHT="27"></a><br><br>
				  <%
					end if
				  %>
				  </td>
					<td width="10%"></td>
					<td width="45%" align="left">
				  <%
					if ShosaiCount <> 1 then
				  %>
						<a href="<%=Application(MyAppSubID & "ShosaiURL")%>?ShosaiPage=After" border="0"><img src="../Image/button/next.gif" border="0" WIDTH="85" HEIGHT="27"></a><br><br>
				  <%
					end if
				  %>
				  </td>
				</tr>
			</table>
		  </td>
		  <% If KengenFlag <> "1" or Session("ComType") = 1 then %>
		    <td width="15%" align="center">
			   <form action="<%= Application(MyAppSubID_ENQ & "ShuseiURL") %>" method="post" name="mainForm">
			      <input type="image" src="../Image/button/shuusei.gif" name="update" value="修正" WIDTH="85" HEIGHT="27">
			   </form>
		    </td>
		    <td width="15%" align="center">
			    <input type="image" src="../Image/button/delete.gif" name="del" value="削除" onClick="del_kakunin()" WIDTH="85" HEIGHT="27">
		    </td>
		  <% else %>
			<td width="15%">
				<form action="<%= Application(MyAppSubID_ENQ & "ShuseiURL") %>" method="post" name="mainForm">
			    </form>
			</td>
			<td></td>
		  <% end if %>
		</tr>
		</table>
		</td></tr>
		<tr><td>
<%

'====================
' 内容表示
'====================
%>
		<table border="0">
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100"><img src="../Image/midashi/title.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="500" colspan="3"><%= Session("MyShosaiValue")(Session("conTitle")) %></td>
			</tr>
			<% '投稿対象企業の表示
			   if (Session("BbsType") = 0 and (Session("ComType") = 2 or Session("ComType") = 1)) or _
			      (Session("BbsType") = 2 and (Session("ComType") = 2 or Session("ComType") = 1)) then %>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100">&nbsp;</td>
				<td valign="middle" align="left">&nbsp;</td>
			</tr>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100"><img src="../Image/midashi/toukou-taishou.gif" border="0" WIDTH="80" HEIGHT="17"></td>
				<td valign="middle" align="left" width="500" colspan="3"><%= toukoutaishou %></td>
			</tr>
			<% end if %>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100">&nbsp;</td>
				<td valign="middle" align="left">&nbsp;</td>
			</tr>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100"><img src="../Image/midashi/kaitou-kigen.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="500" colspan="3"><%= Session("MyShosaiValue")(Session("conKaitoukigen")) %></td>
			</tr>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100">&nbsp;</td>
				<td valign="middle" align="left">&nbsp;</td>
			</tr>
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100"><img src="../Image/midashi/naiyou.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left" width="500" colspan="3"><%= Session("MyShosaiValue")(Session("conNaiyou")) %></td>
			</tr>		
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100">&nbsp;</td>
				<td valign="middle" align="left">&nbsp;</td>
			</tr>			
			<tr>
				<td width="10">&nbsp;</td>
				<td valign="top" nowrap align="left" width="100"><img src="../Image/midashi/file.gif" border="0" WIDTH="73" HEIGHT="17"></td>
				<td valign="middle" align="left">
				<%

	' ネットワークドライブ接続　追加　2003/03/04  S
				
				Set objfs = CreateObject("Scripting.FileSystemObject")	
				strFromPath1 = PlusYen(Session("UploadFileSavePath")) & Session("MyShosaiValue")(Session("conFileMei1"))
				strToPath1 = Server.MapPath("/Aspit") & "\" & MyContentID & "\FILE\" & Session("MyShosaiValue")(Session("conFileMei1"))
'				strToPath1 = Server.MapPath("/Aspit_test") & "\" & MyContentID & "\FILE\" & Session("MyShosaiValue")(Session("conFileMei1"))

	    ' ﾌｧｲﾙのｺﾋﾟｰ
				if Session("MyShosaiValue")(Session("conFileMei1")) <> "" then
					objfs.CopyFile strFromPath1,strToPath1
				end if
				set objfs = nothing
				
	' ネットワークドライブ接続　追加　2003/03/04  E

				
				
				if Session("MyShosaiImage")(Session("conFileMei1")) = "IMG" then %>
					<img src="../KEI/FILE/<%= Session("MyShosaiValue")(Session("conFileMei1")) %>" alt="<%= Session("MyShosaiValue")(Session("conFileMei1K")) %>"><%
				else %>
					<a href="../KEI/FILE<%= Application(MyAppSubID & "ImageDataPath") & "/" & Session("MyShosaiValue")(Session("conFileMei1")) %>" alt="<%= Session("MyShosaiValue")(Session("conFileMei1K")) %>"><%= Session("MyShosaiValue")(Session("conFileMei1K")) %></a><%					
				end if %>
			</tr>
		</table>
		</td></tr>
	    <tr>
		  <td>&nbsp;</td>

		</tr>
<%
	'==========================
	' 詳細情報作成（ChildTable）
	'==========================
	if Application(MyAppSubID & "ChildDataTableName") <> "" then
		order = ""
		kanma = ""
		for i = 1 to Application(MyAppSubID & "ChildSortKeyN")
			SortKey = trim(Application(MyAppSubID & "ChildSortKey" & i))
			SortJun = trim(Application(MyAppSubID & "ChildSortOrder" & i))
			if SortJun = "D" then
				order = order & kanma & SortKey & " DESC" 
			else
				order = order & kanma & SortKey & " ASC" 
			end if
			kanma = " , "
		next	

        if Session("ComType") = 2 and Session("EtsuranFlag") = "1" and Session("BbsType") = 0 or _
			Session("ComType") = 4 and Session("EtsuranFlag") = "1" and Session("BbsType") = 1 or _
			Session("ComType") = 3 and Session("EtsuranFlag") = "1" and Session("BbsType") = 2 then
			sql_and = " and 企業CD = " & Session("ComCD") & " and 店舗CD = " & Session("BrcCD")
		Else
		    sql_and = ""
		end if
		sql = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
			  " where " & Application(MyAppSubID & "DataTableKey") & " = '" & Session("ShosaiItemKey") & "'" & sql_and
		if len(order) > 0 then
			sql = sql & " order by " & order
		end if

		set rs = server.createobject("adodb.recordset")
		rs.open sql,Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

		if err.Number <> 0 then
			Session("ErrorNumber") = err.Number
			Session("ErrorDescription") = err.Description
			Session("ErrorSQL") = sql
			rs.close
			set rs = nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
			Session("ErrorID") = ErrDBConnection
			Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
		end if

		' 事業所名、記載者の初期化
		Session("JigyoushoMei_Shusei") = ""
		Session("Shimei_Shusei") = ""

		iBorderFlg = 0
			
		do while (not rs.eof)
			wRenban = trim(rs.fields("連番"))
			wKaitouTitle = trim(rs.fields("ﾀｲﾄﾙ"))
			wKaitouNaiyou = trim(rs.fields("内容"))
			wKaitoushaMei = trim(rs.fields("回答者名称"))
			wKaitouHizukeChange = rs.fields("回答日")
		    wComCD = trim(rs.Fields("企業CD"))
		    wBrcCD = trim(rs.Fields("店舗CD"))

			' ﾌｫｰﾏｯﾄ変換（日付編集）
			set objFormat = Server.CreateObject("EBCheck.EBComFormat")
			objFormat.Value = wKaitouHizukeChange
			objFormat.VarType = VarType(wKaitouHizukeChange)
			objFormat.FormatJoken = "YYYY年MM月DD日 HH時NN分"
	
			ValueChange = ""
			ValueChange = objFormat.FormatChange
			if ValueChange <> "" then
				wKaitouHizuke = ValueChange
			else
				wKaitouHizuke = wKaitouHizukeChange
			end if 

			if iBorderFlg = 0 then
			%>
				<tr>
					<td align="left">
						<table width="750">
							<tr><td>
							<hr>
							</td></tr>
						</table>
					</td>
				</tr><tr>
					<td>　</td>
				</tr><tr>
			<%
				iBorderFlg = 2
			else
			%>
			
				<tr><td>　</td></tr><tr>
			<%
			end if
			%>
							<td><table width="750" cellspacing="1"><tr><td width="70%"><table cellpadding="0" cellspacing="0" width="100%">
							<tr><td width="75%"><table width="100%" cellspacing="0"><tr><td width="2%">　</td>
							  <td width="9%" bgcolor="<%= ChildTableStripeColor1 %>" NOWRAP>回答者</td><td bgcolor="<%= ChildTableStripeColor1 %>" width="63%"><%= wKaitoushaMei %>&nbsp;&nbsp;</td>
					          </tr></table></td></tr>
					          
							<tr><td width="75%"><table width="100%" cellspacing="0"><tr><td width="2%">　</td>
							  <td bgcolor="<%= ChildTableStripeColor1 %>" width="9%" NOWRAP>回答日付</td><td bgcolor="<%= ChildTableStripeColor1 %>" width="63%"><%= wKaitouHizuke %></td>
							</tr></table></td></tr>
							
							<tr><td width="75%"><table width="100%" cellspacing="0"><tr><td width="2%">　</td>
							<td bgcolor="<%= ChildTableStripeColor2 %>" width="9%" NOWRAP>タイトル</td><td bgcolor="<%= ChildTableStripeColor2 %>" width="63%"><%= wKaitouTitle %></td>
							</tr></table cellspacing="0"></td></tr>
							
							<tr><td width="75%"><table width="100%" cellspacing="0"><tr><td width="2%">　</td>
							  <td bgcolor="<%= ChildTableStripeColor3 %>" width="9%" NOWRAP>内容</td><td bgcolor="<%= ChildTableStripeColor3 %>" width="63%"><%	
								wMoji = funDivide(wKaitouNaiyou)
									if wMoji = "" then
										wMoji = "<BR>"
									end if
								do while wMoji <> "" 
									if wMoji = "<BR>" then
										Response.Write wMoji
									else
									    Response.Write wMoji & "<BR>"
									end if
									wMoji = funDivide(wKaitouNaiyou)
								loop %>
							  </td>
							</tr></table></td></tr></table></td>
								<td rowspan="4" valign="top" width="30%">
							    <table cellpadding="0" cellspacing="0" width="100%">
							        <tr>
							          <td width="50%" align="center">
									<% if Session("ComType") = 1 or wComCD = CStr(Session("ComCD")) and wBrcCD = CStr(Session("BrcCD")) then %>
							          <input type="image" name="shusei" value="修正" onclick="return shusei_kaitou('<%= wRenban %>','<%= wKaitoushaMei %>')" src="../Image/button/shuusei.gif" WIDTH="85" HEIGHT="27">
							          </td>
							          <td width="50%" align="center">
							          <input type="image" name="del" value="削除" onClick="return del_kaitou('<%= wRenban %>')" src="../Image/button/delete.gif" WIDTH="85" HEIGHT="27">
								    <% else %>
								      </td>
								      <td>
									<% end if %>
							          </td>
							        </tr>
							    </table>
							  </td></tr></table></td></tr>

				<%
				rs.movenext
			loop 			
			if iBorderFlg <> 0 then
			%>
				<tr><td>　</td></tr></table>
			<%
			end if

			rs.close
			set rs = nothing
		end if
		set objKengenCheck = nothing

	
	'ネットワークドライブドライブを削除　追加　2003/03/04 S
		WshNetwork.RemoveNetworkDrive agstrDriveName
		set WshNetwork = Nothing
	'ネットワークドライブドライブを削除　追加　2003/03/04 S


		%>


</body>
</html>
<%
'***********************************************************
'関数名:Replace_String
'
'引　数:varData		(i/ ):置換対象文字列
'		varChgStr	(i/ ):対象文字列
'		varRepStr	(i/ ):置換文字列
'
'戻り値:置換後の文字列
'
'***********************************************************
public Function Replace_String(varData,varChgStr,varRepStr)

	Replace_String = ""

	IF IsNull(varData) Or Len(Trim(varData)) = 0 Then
		Exit Function
	End IF

	Replace_String = Replace(varData,varChgStr,varRepStr)

End Function

'=========================
' 文字列抽出処理（改行ｺｰﾄﾞ）
'=========================
function funDivide(Moji)
	Pos = instr(Moji,chr(13))
	if Pos <> 0 then
		funDivide = left(Moji, Pos -1)
		Moji = right(Moji, len(Moji) - Pos)
	else
		funDivide = Moji
		Moji = ""
	end if	
end function
%>


<%

	'  ネットワークドライブ接続用　追加　2003/03/04

function BuildTestDirectory()
'************************************************************************
'*  関数名　　: BuildTestDirectory 
'*  版数　　　: 001
'*  機能概要　: ディレクトリのチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim FSO
dim xPath
dim xCreatePath
dim i
Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
Dim xTime			'時間カウント変数
Dim xCnt			'トライ回数カウント変数
Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim xChkFlg

	BuildTestDirectory = False
	
	On Error Resume Next
	
	'ネットワークドライブの作成
	Set WshNetwork = CreateObject("WScript.Network")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
'					call asDisplayMsg ("只今サーバーが込み合っています。しばらくしてからもう一度行ってください。")
					exit function
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false
	Set FSO = Server.CreateObject("Scripting.FileSystemObject")
	xPath = Session("UploadFileSavePath")
	xPath = PlusYen(xPath)

	'指定フォルダの存在チェック(なければ作成)
	if not FSO.FolderExists(xPath) then
		xCreatePath = ""
		xCnt = 0
		xChkFlg = false
		for i=1 to len(xPath)
			if mid(xPath,i,2) = "\\" then
				xCnt = xCnt + 1
				xChkFlg = true
			end if
			if xChkFlg = true then
				if xCnt = 1 then
				'ドライブチェック
					if not FSO.DriveExists(xCreatePath) then
'						call asDisplayMsg ("サーバーに指定ドライブが用意されていません。<br>システム管理者にご連絡下さい。")
						set FSO = nothing
						exit function
					end if
				else
				'フォルダチェック。なければ作成
					if not FSO.FolderExists(xCreatePath) then 
						FSO.CreateFolder(xCreatePath)	'指定ディレクトリの作成
					end if
				end if
				xChkFlg = false
			end if
			xCreatePath = xCreatePath & mid(xPath,i,1)
		next
	end if

	if err.number <> 0 then
		call asDisplayMsg(err.description)
		set FSO = nothing
		exit function
	end if
	
	set FSO = nothing
	BuildTestDirectory = True	
end function
%>

<%
function PlusYen(xPath)
'************************************************************************
'*  関数名　　: function PlusYen(xPath)
'*  版数　　　: 001
'*  機能概要　: \を\\に変える
'*  引数　　　: xPath:パス
'*  戻り値　　: 変換後パス
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	if right(xPath,1) <> "\" then
		xPath = xPath & "\"
	end if
	xTemp = ""
	for i=1 to len(xPath)
		if mid(xPath,i,1) = "\" then
			xTemp = xTemp & mid(xPath,i,1) & "\"
		else
			xTemp = xTemp & mid(xPath,i,1)
		end if
	next
	PlusYen = xTemp
end function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>