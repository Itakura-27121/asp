<%@ LANGUAGE = VBSCRIPT %>
<% Response.Buffer = True %>
<%
'-------------------------------------------------------------------------------
' ?^?C?g??  ?F???o?i?f?|?A?j
' ?t?@?C?????FKEIIchiran.asp
' ?????a?e  ?F?e???\?|?e?[?u???d?\?|?・?e
' ?o?l      ?F 
' ???i??    ?FAll Rights Reserved. Copyright (C) 2001 ?u?{???j?V?X???R?i?D
'-------------------------------------------------------------------------------
%>

<!-- #include file="./InitProc.inc" -->
<!-- #include file="./Adovbs.inc" -->
<!-- #include file="../AspitConst.inc" -->

<!-- この行はＡＰ生成ウィザードで作成される -->
<%
dim iPageEnd
dim iMaeFlg
dim iTugiFlg

iMaeFlg = 0
iTugiFlg = 0

MyAppSubID = "KEI"
MyAppSubName = "掲示板"
MyAppSubID_ENQ = "KEI"
MyAppDirectory = "KEI"
Session("AppSubID") = MyAppSubID
Session("AppDirectory") = MyAppDirectory

'--2002/05/02 対応（始まり）
if len(session("sql_where")) = 0 then
	Response.Redirect Application(MyAppSubID &"JokenURL")
end if
'--2002/05/02 対応（終わり）

IchiranTableBorder = "0"                        '一覧表示テーブルのBorder
' %CUSTOMIZE 2(1)%
IchiranTableAlign = "center"                    '一覧表示テーブルのAlign
IchiranTableCellpadding = "3"                   '一覧表示テーブルのCellpadding
IchiranPageLines = "5"                          '一覧表示テーブルの１ページ表示行数
TitleStringFontColor = ""                       'ページタイトル文字の色
TitleStringFontSize = ""                        'ページタイトル文字のフォント
' %CUSTOMIZE 2(3)%
IchiranHeadColor = "LightGoldenrodYellow"       '一覧見出し行の背景色
IchiranHeadMojiColor = "Black"                  '一覧見出し行の文字色
' %CUSTOMIZE 2(4)%
IchiranLineColor1 = "LightCyan"                 '一覧行の背景色(偶数行)
IchiranLineColor2 = "PowderBlue"                '一覧行の背景色(奇数行)
IchiranMojiColor = "Black"                      '一覧行の文字色
SortBackColor = "CornflowerBlue"                '一覧並び替えボタンの背景色
SortFontColor = "White"                         '一覧並び替えボタンの文字色

TaguChoiceFontColor = "Yellow"                  '選択されたﾀｸﾞの文字色
TaguColor = "CornflowerBlue"                    'ﾀｸﾞの背景色

IchiranJokenURL = "IchiranJoken.asp"            '検索条件設定ＡＳＰ

conTitleLength = 30
conShimeiLength = 30

%>
<html>
<head>
<meta http-equiv="Content-Type" content="text/html; charset=shift_jis">
<meta name="GENERATOR" content="UNISYS Bizaction 2.11">
<meta name="ProgId" content="FrontPage.Editor.Document">
<title><%= Session("LinkType") %></title>
<link REL="stylesheet" TYPE="text/css" HREF="../ichiran.css">

<script LANGUAGE="JavaScript">
function clickHandler() {
  var targetId, srcElement, targetElement;
  srcElement = window.event.srcElement;
  if (srcElement.className == "Outline") {
     targetId = srcElement.id + "d";
     targetElement = document.all(targetId);
     if (targetElement != null) {
        if (targetElement.style.display == "none") {
            targetElement.style.display = "";
            srcElement.src = "../image/mark/ix_open.gif";
        } else {
            targetElement.style.display = "none";
            srcElement.src = "../image/mark/ix_book.gif";
        }
    }
  }
}

document.onclick = clickHandler;

</script>

<script LANGUAGE="JavaScript">
<!--
// 必須入力ﾁｪｯｸ、日付ﾁｪｯｸ
function datecheck(wDate1,wDate2) {
    if (wDate1 == 'NG') {
        alert("日付を正しく指定して下さい。")
    } else {
        if (wDate2 == 'NG') {
            alert("日付を正しく指定して下さい。")
        } else {
            if (wDate1 == 'NG2') {
                alert("日付を正しく指定して下さい。")
            }
        }
    }
}
-->
</script>

<script language="VBScript">
    dim activeListElement
    set activeListElement=nothing
    set oldListElement=nothing
    
    function resolveHit(this)
        dim el
        
        set el=document.elementFromPoint(window.event.x,window.event.y)
        set ul=nothing
        set li=nothing
        select case el.nodeName
            case "LI"
                set li=el
                if el.childNodes.length=3 then
                    set ul=el.childNodes(2)
                end if
            case "SPAN"
                set li=el.parentElement
                if li.childNodes.length=2 then
                    set ul=li.childNodes(1)
                end if
            case else
                exit function
        end select
        if not (ul is nothing) then
            if el.nodeName <> "SPAN" then
                if ul.style.display="none" then
                    ul.style.display="block"
                    li.style.listStyleImage="URL(../image/mark/ix_open.gif)"
                else
                    ul.style.display="none"
                    li.style.listStyleImage="URL(../image/mark/ix_book.gif)"
                end if
            end if
        end if

    end function
        

</script>

</head>
<base target>

<body style="margin:0px;" onload="datecheck('<%= Session("S_DateFlagF") %>','<%= Session("S_DateFlagT")%>')">
<!-- #include file="../Kengen.inc" -->
<table cellspacing="0" cellpadding="0" border="0" width="750">
<% if Session("LinkType") = "本部からのお知らせ" Then %>
    <tr><td><img src="../Image/header/KEI-HO-I.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様からの問い合わせ" Then %>
    <tr><td><img src="../Image/header/KEI-GA-I.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様への問い合わせ" Then %>
    <tr><td><img src="../Image/header/KEI-TO-I.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "取引先様からのお知らせ" Then %>
    <tr><td><img src="../Image/header/OSI-TO-I.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% elseif Session("LinkType") = "外食企業様へのお知らせ" then %>
    <tr><td><img src="../Image/header/OSI-GA-I.gif" WIDTH="776" HEIGHT="55"></td></tr>
<% end if %>
    <tr><td>&nbsp;</td></tr>
<%
    on error resume next

    MyContentID = "KEI"          ' ｺﾝﾃﾝﾂID

    ErrDBConnection = "E001007"         'DBｱｸｾｽｴﾗｰ
    'ErrDBConnection = "E02001"         'DBｱｸｾｽｴﾗｰ
    
    ' 動的並び替え項目存在ﾁｪｯｸ
    if Application(MyAppSubID & "SortKouhoN") > 0 then
        SortFlag = true
    else
        SortFlag = false
    end if

    '=======================
    ' 検索条件作成（Where句）
    '=======================
    sql = ""
    sql_display = ""
    order = ""
    order_display = ""
    kanma = ""
    '------------------------
    ' 並び替え条件作成（条件）
    '------------------------
    for i = 1 to 2
        ' 並び替えKEY条件が重複している場合（重複KEYをｸﾘｱ）
        if Session("SortItem" & i) = Session("SortItem" & i+1) then
            Session("SortItem" & i+1) = ""
        end if
        if i = 1 then
            if Session("SortItem" & i) = Session("SortItem" & i+2) then
                Session("SortItem" & i+2) = ""
            end if
        end if
    next
    for i = 1 to 3
    ' 並び替え条件を選択した場合
        if Session("SortItem" & i) <> "" then
            SortKey = trim(Session("SortItem" & i))
            for j = 1 to Application(MyAppSubID & "SortKouhoN")
                if Session("SortItem" & i) = Application(MyAppSubID & "SortKouho" & j) then
                    SortKey_display = trim(Application(MyAppSubID & "SortKouhoName" & j))
                end if
            next
            SortJun = trim(Session("SortJun" & i))
            if SortJun = "d" then
                order = order & kanma &  SortKey & " DESC"
                order_display = order_display & kanma &  SortKey_display & " 降順"
            else
                order = order & kanma &  SortKey & " ASC"
                order_display = order_display & kanma &  SortKey_display & " 昇順"
            end if
            kanma = " , "
        end if
    next

    '------------------------
    ' 並び替え条件作成（一覧）
    '------------------------
    if Session("SortItem") <> "" then
        ' 並び替えを選択した場合
        SortKey = trim(Session("SortItem"))
        for i = 1 to Application(MyAppSubID & "SortKouhoN")
            if Session("SortItem") = Application(MyAppSubID & "SortKouho" & i) then
                SortKey_display = trim(Application(MyAppSubID & "SortKouhoName" & i))
            end if
        next
        order = SortKey & " ASC"
        order_display = SortKey_display & " 昇順"
    end if

    ' 並び替えを選択しない場合
    if order = "" then
        for i = 1 to Application(MyAppSubID & "IchiranSortKeyN")
            SortKey = trim(Application(MyAppSubID & "IchiranSortKey" & i))
            SortKey_display = trim(Application(MyAppSubID & "IchiranSortKeyName" & i))
            SortJun = trim(Application(MyAppSubID & "IchiranSortOrder" & i))
            if SortJun = "D" then

                order = order & kanma &  SortKey & " DESC"
                order_display = order_display & kanma &  SortKey_display & " 降順"
            else

                order = order & kanma &  SortKey & " ASC"
                order_display = order_display & kanma &  SortKey_display & " 昇順"
            end if
            kanma = " , "
        next
    end if
    'ＳＱＬ文　企業タイプごとの作成
    if Session("ComType") <> 1 then
        if Session("BbsType") = 0 then           '外食企業様からの問い合わせ or 取引先様への問い合わせ
            if Session("ComType") = 2 then       ''利用者＝取引先
                sql_and = "(対象企業CD is null or 対象企業CD =" & Session("ComCD") & ") and 掲示板種類 =" & Session("BbsType") & " and "
                sql_aspdata = "(" & sql_and & "企業CD = " & conAspitKiyouCD & ") or "
                sql_on = " C.企業CD = D.企業CD "
                sql_key = "仕入先CD"
                sqlFlg = 1
            elseif Session("ComType") = 3 then   ''利用者＝本部
                sql_and = " 企業CD =" & Session("ComCD") & " and 掲示板種類 =" & Session("BbsType") & " and "
                sqlFlg = 0
            end if
        elseif Session("BbsType") = 1 then       '本部からのお知らせ
                sql_and = " 企業CD =" & Session("ComCD") & " and 掲示板種類 =" & Session("BbsType") & " and "
                sqlFlg = 0
        elseif Session("BbsType") = 2 then       '取引先様からのお知らせ or 外食企業様へのお知らせ
            if Session("ComType") = 2 then       ''利用者＝取引先
                sql_and = " 企業CD =" & Session("ComCD") & " and 掲示板種類 =" & Session("BbsType") & " and "
                sqlFlg = 0
            elseif Session("ComType") = 3 then   ''利用者＝本部
                sql_and = "(対象企業CD is null or 対象企業CD =" & Session("ComCD") & ") and 掲示板種類 =" & Session("BbsType") & " and "
                sql_aspdata = "(" & sql_and & "企業CD = " & conAspitKiyouCD & ") or "
                sql_on = " C.企業CD = D.仕入先CD "
                sql_key = "企業CD"
                sqlFlg = 1
            end if
        end if      
    else 
          sql_and = " 掲示板種類 =" & Session("BbsType") & " and "
          sqlFlg = 0
    end if

    if len(session("sql_where")) > 0 then
'       sql_where = " where " & sql_and & "(" & Session("sql_where") & ")"
        sql_where = " where " & sql_aspdata & sql_and & "(" & Session("sql_where") & ")"
'       sql_where = " where " & sql_aspdata  & "(" & Session("sql_where") & ")"
        sql_display = Session("sql_where_display")
    else
        sql_where = ""
    end if

    ' Account条件判定
    if Application(MyAppSubID & "AccountKensaku") = "1" then
        if sql_where <> "" then
            sql_where = sql_where & " and " & Application(MyAppSubID &"AccountItemID") & " = '" & Session("AccountID") & "' "
        else
            sql_where = " where " & Application(MyAppSubID &"AccountItemID") & " = '" & Session("AccountID") & "' "
        end if
    end if

    if len(order) > 0 then
        sql_order = "order by " & order
    else
        sql_order = ""
    end if

    '=================
    ' 検索結果一覧作成
    '=================
'    sql = "SELECT * FROM　" & Application(MyAppSubID & "DataTableName") & "　" & sql_where & "　" & sql_order

    if sqlFlg = 0 then
        sql = "SELECT A.*, (CASE WHEN B.W_COUNT >0 THEN '*' END) AS W_Result" &_
            " FROM (SELECT * FROM " & Application(MyAppSubID & "DataTableName") & ") A Left JOIN" &_
            " (SELECT 投稿番号, COUNT(*) AS W_COUNT FROM  M_掲示板回答 GROUP BY 投稿番号) B" &_
            " ON A.投稿番号 = B.投稿番号 " & sql_where & " " & sql_order 
    else
        sql = "SELECT C.*,D.* FROM (SELECT A.*, (CASE WHEN B.W_COUNT > 0 THEN '*' END) AS W_Result" &_
            " FROM (SELECT * FROM " & Application(MyAppSubID & "DataTableName") & ") A Left JOIN" &_
            " (SELECT 投稿番号, COUNT(*) AS W_COUNT FROM  M_掲示板回答 GROUP BY 投稿番号) B" &_
            " ON A.投稿番号 = B.投稿番号 " & sql_where & ") C INNER JOIN (SELECT * FROM M_企業選択 where " & sql_key & " = " &_
            Session("ComCD") & ") D on " & sql_on & sql_order 
    end if
'   sql = "select A.* from (select DISTINCT (先頭投稿番号) sentou from " & Application(MyAppSubID & "DataTableName") & sql_where & " LEFT OUTER JOIN " & Application(MyAppSubID & "DataTableName") & " A on A.先頭投稿番号 = B.sentou " & sql_order 
    sql_display = sql_display & "／ソート："  & order_display

    ' Downloadﾍﾟｰｼﾞで使用するsqlのｾｯﾄ
    Session("sql_download") = sql

    set rsList = server.createobject("adodb.recordset")
    rsList.open sql, Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly

    if err.Number <> 0  then
        Session("ErrorNumber") = err.Number
        Session("ErrorDescription") = err.Description
        Session("ErrorSQL") = sql
        Session("ErrorID") = ERRDBConnection
        rsList.close
        set rs = nothing
        Session("ErrorID") = ErrDBConnection
        Response.Redirect ("./errors.asp" & "?AppID=" & MyAppID)
    end if

    ' 総ﾚｺｰﾄﾞ件数取得
    PageN = rsList.recordcount

    ' 1ﾍﾟｰｼﾞ表示数
    IchiranPageMaxLine = Application(MyAppSubID & "IchiranMaxLine")


    ' 総ﾍﾟｰｼﾞ数取得
    if Cint(PageN) > Cint(IchiranPageMaxLine) then
        Page = Cint(PageN) / Cint(IchiranPageMaxLine)
        if Cint(PageN) mod Cint(IchiranPageMaxLine) <> 0 then
            Page = Cint(int(Page)) + 1
        end if
    end if

'検索追加　ＳＴＡＲＴ

    ' 初期設定
    Session("ENQID") = MyAppSubID_ENQ

    Session("DropDown_Cnt") = 0         ' ﾄﾞﾛｯﾌﾟﾀﾞｳﾝﾎﾞｯｸｽ項目ｶｳﾝﾀ
    
    ' ｴﾗｰﾒｯｾｰｼﾞIDｾｯﾄ
    ErrDBConnection = "E004001"         ' DBｱｸｾｽｴﾗｰ

    ' ﾃｰﾌﾞﾙ名設定(候補登録ﾃｰﾌﾞﾙ)
    TableNameE = "EB004Kouho"
    TableNameU = Application("MyAppID") & "_Kouho"

    ' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄの生成(項目の並びを格納)
    set Session("Enqueteobj") = CreateObject("Scripting.Dictionary")

    %>

    <tr><td>
        <table width="750" height="40" border="0" cellspacing="0" cellpadding="0">
            <tr>
                 <td width="15%" align="center">
                    <form action="<%= Application("portal") %>" method="post">
                    <input type="image" src="../Image/button/top-go.gif" WIDTH="85" HEIGHT="27">
                    </form>
                 </td>
                <td width="85%" align="right">
                <% if Session("ComAuthority") = 2 then %>
                    <form action="../KEI/<%= Application(MyAppSubID_ENQ & "EnqueteURL")%>?ENQID=<%= MyAppSubID %>&amp;StartFlg=true" method="post">
                    <input type="image" src="../Image/button/toukou.gif" name="toukou" value="投稿する" WIDTH="85" HEIGHT="27">    
                    </form>
                <% end if %>
                </td>
            </tr>
        </table>
    </td></tr>

    <tr><td>
        <table>
            <tr>
                <td width="15%">&nbsp;</td>
                <td width="85%">
                    <form action="<%= MyAppID & IchiranJokenURL %>" method="post" id="form1" name="mainForm">
                    <table border="0" cellpadding="0" cellspacing="0">
                        <tr><td>
                            <table><tr>
                                    <td width="70">キーワード</td>
                                    <td>
                                    <input type="text" name="S_Keyword" value="<%= Session("S_Keyword") %>" size="40" maxlength="40">&nbsp;&nbsp;</td>
                                    <% if Session("S_Title") = "1" then %>
                                    <td><input type="checkbox" name="S_Title" value="1" checked>タイトル&nbsp;&nbsp;</td>
                                    <% else %>
                                    <td><input type="checkbox" name="S_Title" value="1">タイトル&nbsp;&nbsp;</td>
                                    <% end if%>

                                    <% if Session("S_Naiyou") = "1" then %>
                                    <td><input type="checkbox" name="S_Naiyou" value="1" checked>内容&nbsp;&nbsp;</td>
                                    <% else %>
                                    <td><input type="checkbox" name="S_Naiyou" value="1">内容&nbsp;&nbsp;</td>
                                    <% end if%>
            
                                    <% if Session("S_Toukousha") = "1" then %>
                                    <td><input type="checkbox" name="S_Toukousha" value="1" checked>投稿者</td>
                                    <% else %>
                                    <td><input type="checkbox" name="S_Toukousha" value="1">投稿者</td>
                                    <% end if%>
                            </tr></table>
                        </td></tr>
                        <tr><td>
                            <table><tr>
                                <td width="70">投稿日</td>
                                <td>
                                    <select name="S_dropdownYearF">
                                    <% if cint(Session("S_dropdownYearF")) = 0 then %>
                                    <option value="0" selected>　</option>
                                    <% else %>
                                    <option value="0">　</option>
                                    <% end if
                                    for i = Year(now)-4 to Year(now) step 1
                                        if cint(Session("S_dropdownYearF")) = i then %>
                                        <option value="<%= i%>" selected><%= i%></option>
                                        <% else %>
                                        <option value="<%= i%>"><%= i%></option>
                                        <% end if
                                    next %>
                                    </select>
                                    年&nbsp;
                                </td>
                                <td>
                                    <select name="S_dropdownMonthF">
                                    <% if cint(Session("S_dropdownMonthF")) = 0 then %>
                                    <option value="0" selected>　</option>
                                    <% else %>
                                    <option value="0">　</option>
                                    <% end if
                                    for i = 1 to 12                 
                                        if cint(Session("S_dropdownMonthF")) = i then %>
                                        <option value="<%= i%>" selected><%= i%></option>
                                        <% else %>
                                        <option value="<%= i%>"><%= i%></option>
                                        <% end if
                                    next %>
                                    </select>
                                    月&nbsp;
                                </td>
                                <td>
                                    <select name="S_dropdownDayF">
                                    <%if cint(Session("S_dropdownDayF")) = 0 then%>
                                    <option value="0" selected>　</option>
                                    <%else%>
                                    <option value="0">　</option>
                                    <%end if
                                    for i = 1 to 31
                                        if cint(Session("S_dropdownDayF")) = i then%>
                                        <option value="<%= i%>" selected><%= i%></option>
                                        <%else%>
                                        <option value="<%= i%>"><%= i%></option>
                                        <%end if
                                    next%>
                                    </select>
                                    日&nbsp;
                                </td>
        
                                <td>&nbsp;&nbsp;～&nbsp;&nbsp;</td>
                                <td>
                                <select name="S_dropdownYearT">
                                <% if cint(Session("S_dropdownYearT")) = 0 then %>
                                    <option value="0" selected>　</option>
                                <% else %>
                                    <option value="0">　</option>
                                <% end if
                                for i = Year(now)-4 to Year(now) step 1
                                    if cint(Session("S_dropdownYearT")) = i then %>
                                    <option value="<%= i%>" selected><%= i%></option>
                                    <% else %>
                                    <option value="<%= i%>"><%= i%></option>
                                    <% end if
                                next %>
                                </select>
                                年&nbsp;
                            </td>
                            <td>
                                <select name="S_dropdownMonthT">
                                <%if cint(Session("S_dropdownMonthT")) = 0 then%>
                                <option value="0" selected>　</option>
                                <%else%>
                                <option value="0">　</option>
                                <%end if
                                for i = 1 to 12                 
                                    if cint(Session("S_dropdownMonthT")) = i then%>
                                    <option value="<%= i%>" selected><%= i%></option>
                                    <%else%>
                                    <option value="<%= i%>"><%= i%></option>
                                    <%end if
                                next%>
                                </select>
                                月&nbsp;
                            </td>
                            <td>
                                <select name="S_dropdownDayT">
                                <%if cint(Session("S_dropdownDayT")) = 0 then%>
                                <option value="0" selected>　</option>
                                <%else%>
                                <option value="0">　</option>
                                <%end if
                                for i = 1 to 31
                                    if cint(Session("S_dropdownDayT")) = i then%>
                                    <option value="<%= i%>" selected><%= i%></option>
                                    <%else%>
                                    <option value="<%= i%>"><%= i%></option>
                                    <%end if
                                next%>
                                </select>
                                日&nbsp;
                            </td>
                          </tr>
                        </table>
                        </td>
                     </tr>
                    <tr>
                      <td>
                        <table>
                          <tr>
                            <% if Session("S_Sentaku") = "1" then %>
                            <td><input type="checkbox" name="S_Sentaku" value="1" checked>検索結果から、さらに絞り込み検索&nbsp;&nbsp;</td>
                            <% else %>
                            <td><input type="checkbox" name="S_Sentaku" value="1">検索結果から、さらに絞り込み検索&nbsp;&nbsp;</td>
                            <% end if%>
                            <td><input type="image" src="../Image/button/kensaku.gif" name="search" value="検索" WIDTH="85" HEIGHT="27">   </td>
                          </tr>
                        </table>
                      </td>
                    </tr>   
                    </table>
                </form>
            </td>
          </tr>
       </table>
     </td>
   </tr>
    <tr>
       <td>
    <%
'検索追加　ＥＮＤ

    IchiranPageNow = request.querystring("AddPage")
    if IchiranPageNow = "" then
        IchiranPageNow = 1
    end if

    if IchiranPageNow = "" then
        IchiranPageNow = 1
    end if

    DisplayLine = (( IchiranPageNow - 1 ) * IchiranPageMaxLine) + 1
    if PageN = 0 then
        Response.Write "<TABLE width=620 border=0 cellspacing=0 cellpadding=0><TR><TD align=center><B>条件に一致するデータはありません。</B></TD></TR></TABLE></TABLE>"
        Response.End
    end if
    Session("IchiranPageNow") = IchiranPageNow %>

    <!-- 表示行数,並び替えの表示 -->
    <table width="100%" border="0">
    <% 
    iPageEnd = DisplayLine + Application(MyAppSubID & "IchiranMaxLine") - 1
    if iPageEnd > PageN then
        iPageEnd = PageN
    end if

' ADD 00/09/14
    %>
    <tr><td>
    &nbsp;<%= PageN %>件該当（<%= DisplayLine %>～<%= iPageEnd %>件表示）
   <!-- &nbsp<%= PageN %>件該当 -->
    </td></tr>  
    <tr><td>
            <table width="750" cellspacing="0" cellpadding="0" border="0">
                <tr>
                    <td width="30%">&nbsp;</td>
                    <td width="40%">
                    <table width="50%" cellspacing="0" cellpadding="0" border="0" align="center">
                      <tr>
                      <td width="50%" align="center">   
                            <%
                            if IchiranPageNow > 1 then
                                    iMaeFlg = 1
                                    response.write "<a  href=" & Application(MyAppSubID & "IchiranURL") & "?AddPage=" & Session("IchiranPageNow")-1 & ">前の２０件</a>"
                            end if
                            %>
                      </td>
                      <td width="50%" align="center">
                            <%
                            if iPageEnd <> PageN then
                                    iTugiFlg = 1
                                    response.write "<a  href=" & Application(MyAppSubID & "IchiranURL") & "?AddPage=" & Session("IchiranPageNow")+1 & ">次の２０件</a>"
                            end if
                            %>
                      </td>
                      </tr>
                    </table></td>
                    <td width="30%">&nbsp;</td>
                  </tr>
            </table>
    </td></tr>
    <tr><td align="center">
    
    <table width="95%" cellpadding="0" cellspacing="0" border="0">
        <tr><th width="7%" align="left">回答</th><th width="22%" align="left">投稿日</th><th width="31%" align="left">タイトル</th><th width="24%" align="left">投稿者</th><th width="16%" align="left">回答期限</th></tr>
        <tr><td colspan="6"><hr></td></tr>
        <tr><td colspan="6">
    <%

    ' ディクショナリオブジェクトに投稿内容を格納する
    set Session("Ichiranobj") = CreateObject("Scripting.Dictionary")
    
    rsList.movefirst
    if DisplayLine > 1 then
        for i = 1 to (DisplayLine - 1)
            if not rsList.EOF then
                rsList.movenext
            end if
        next
    end if

    j = 0
    Kugiri = "&nbsp;"
    set objFormat = Server.CreateObject("EBCheck.EBComFormat")
    Set objStringCheck = Server.CreateObject("StringCheck.EBComStringCheck")
    do while (not rsList.eof) and (IchiranPageMaxLine - j) > 0 
        j = j + 1
            EtsuranFlag = ""
            EtsuranFlag = rsList.fields("閲覧ﾌﾗｸﾞ")
            Session("Etsuran" & j) = EtsuranFlag
'   Response.Write "閲覧ﾌﾗｸﾞ" & Session("Etsuran" & j)      
        for i = 1 to Application(MyAppSubID & "IchiranItemN")
            Item_i = Application(MyAppSubID & "IchiranItemID" & i)

            Value = rsList.fields(Item_i)
            wValue = Value
'           ValueOrgLen = lenb(trim(value))

            if Trim(Item_i) = "ﾀｲﾄﾙ" or Trim(Item_i) = "投稿者名称" then
                if Trim(Item_i) = "ﾀｲﾄﾙ" then
                    HyojiMaxLen = conTitleLength
                elseif Trim(Item_i) = "投稿者名称" then
                    HyojiMaxLen = conShimeiLength
                end if
                ConvStrValue = Value
            %>
                <!-- #include file="../FuncConvStr.inc" -->
            <%
                Value = ConvStrValue
            end if

                
            ' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄのKey部分の作成
            if Item_i = "投稿番号" then
                IchiranKey = trim(Value)
            else
                '------------
                ' ﾌｫｰﾏｯﾄ設定
                '------------
                if Application(MyAppSubID & "Format" & i) <> "" then
                    set objFormat = Server.CreateObject("EBCheck.EBComFormat")
                    objFormat.Value = wValue
                    objFormat.VarType = VarType(wValue)

                    ' ﾌｫｰﾏｯﾄ変換
                    if Item_i = "投稿日" then
                        objFormat.FormatJoken = "YYYY年MM月DD日 HH時NN分"
                    elseif Item_i = "回答期限日" then
                        objFormat.FormatJoken = "YYYY年MM月DD日"
                    end if

'                   objFormat.FormatJoken = Application(MyAppSubID & "Format" & i)
        
                    ValueChange = ""
                    ValueChange = objFormat.FormatChange
                    if ValueChange <> "" then
                        Value = ValueChange
                    end if
                end if


                if Application(MyAppSubID & "ShosaiItemN") > 0 then
                    if Trim(Item_i) = "ﾀｲﾄﾙ" then
                        TitleValue = Value
                        Value = "<a " & "class=""Keijiban""" & " href=" & Application(MyAppSubID & "shosaiURL") & "?code=" & trim(IchiranKey) & ">" & Value & "</a>"
                        Value = "「" & Value & "」"
                    end if
                end if

                ' 空白詰め（"..."の３byte分を加えて調整）
                if Trim(Item_i) = "ﾀｲﾄﾙ" then
                    objStringCheck.chkString = TitleValue
                    strlength = objStringCheck.chkByte
                    do while (conTitleLength + 3) - strlength > 0
                        Value = Value & Kugiri
                        strlength = strlength + 1
                    loop
                elseif Trim(Item_i) = "投稿者名称" then
                    objStringCheck.chkString = Value
                    strlength = objStringCheck.chkByte
                    do while (conShimeiLength + 3) - strlength > 0
                        Value = Value & Kugiri
                        strlength = strlength + 1
                    loop                                    
                end if


                ' ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄのItem部分の作成
                if Trim(Item_i) = "投稿日" then
                    IchiranItem = Value
                elseif Trim(Item_i) = "W_Result" then
                    if isnull(Value) or value = "" then
                        IchiranItem = IchiranItem & Kugiri & space(1)
                    else
                        IchiranItem = IchiranItem & Kugiri & "<FONT color=red>" & Value & "</FONT>"
                    end if
                else
                    IchiranItem = IchiranItem & Kugiri & Value
                end if
            
            end if
        next
        IchiranItem = IchiranItem & Kugiri  
        'ﾃﾞｨｸｼｮﾅﾘｵﾌﾞｼﾞｪｸﾄ作成
        Session("Ichiranobj").add IchiranKey,IchiranItem
        
        rsList.movenext
    loop
    
    set objFormat = nothing
    %>

<%
    ' 一覧表（treeview）の作成 
    
    wItem = Session("Ichiranobj").Items
    wKey = Session("Ichiranobj").Keys 
    set RsTree = server.createobject("adodb.recordset") 
    set objFormat = Server.CreateObject("EBCheck.EBComFormat") %>
    <div ID="Out0"><%
        for i = 0 to Session("Ichiranobj").count - 1 
            ' 投稿の表示
            sql_treeview = "select count(*) as CountNO from " & Application(MyAppSubID & "ChildDataTableName") & _
                           " where " & Application(MyAppSubID & "DataTableKey") & " = '" & wKey(i) & "'"        

            RsTree.open sql_treeview, Session(MyAppSubID & "UDbConnection"),adOpenStatic,adLockReadOnly 
            KaitouCount = RsTree.fields("CountNO") 
            RsTree.Close
            
            %><br><%

            if i Mod 2 = 0 then %>
                <span class="KEI1">&nbsp;&nbsp;<%
            else %>
                <span class="KEI1">&nbsp;&nbsp;<%
            end if %>
        <%  'フォルダ表示、回答表示の判断
            if  KaitouCount > 0 and Session("ComType") = 2 and Session("BbsType") = 2 or _
                KaitouCount > 0 and Session("ComType") = 3 and Session("BbsType") = 0 or _
                KaitouCount > 0 and Session("ComType") = 3 and Session("BbsType") = 1 or _
                KaitouCount > 0 and Session("ComType") = 1  then %> 
                <%= KaitouCount %>&nbsp;&nbsp;<img SRC="../image/mark/ix_book.gif" HEIGHT="10" WIDTH="12" ID="Out<%= i + 1 %>d" CLASS="Outline" STYLE="cursor: hand" WIDTH="16" HEIGHT="16">&nbsp;&nbsp;<%= wItem(i)%></span><%
            elseif KaitouCount > 0 and Session("Etsuran" & i+1) <> "1" then %>
                &nbsp;&nbsp;<img SRC="../image/mark/ix_book.gif" HEIGHT="10" WIDTH="12" ID="Out<%= i + 1 %>d" CLASS="Outline" STYLE="cursor: hand" WIDTH="16" HEIGHT="16">&nbsp;&nbsp;<%= wItem(i)%></span><%
            elseif KaitouCount > 0 and Session("Etsuran" & i+1) = "1" then %>
                <!-- #include file="./Treeview.inc" -->
                <%  if viewFlag = "0" then %>
                    &nbsp;&nbsp;<img SRC="../image/mark/ix_book.gif" HEIGHT="10" WIDTH="12" ID="Out<%= i + 1 %>d" CLASS="Outline" STYLE="cursor: hand" WIDTH="16" HEIGHT="16">&nbsp;&nbsp;<%= wItem(i)%></span><%
                    else %>
                    &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%= wItem(i)%></span><%
                    end if
            else %>
                &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%= wItem(i)%></span><%        '回答なし
            end if
            
            %><br><%
            if Session("ComType") = 4 and Session("Etsuran" & i+1) = "1" and Session("BbsType") = 1 or _
               Session("ComType") = 2 and Session("Etsuran" & i+1) = "1" and Session("BbsType") = 0 or _
               Session("ComType") = 3 and Session("Etsuran" & i+1) = "1" and Session("BbsType") = 2 then
                sql_and2 = " and 企業CD = " & Session("ComCD") & " and 店舗CD = " & Session("BrcCD")
            else
                sql_and2 = ""
            end if
            ' 回答の表示
            sql_treeview = "select * from " & Application(MyAppSubID & "ChildDataTableName") & _
                           " where " & Application(MyAppSubID & "DataTableKey") & " = '" & wKey(i) & "'" & sql_and2 & " order by 回答日 desc"       

            RsTree.open sql_treeview, Session(MyAppID & "UDbConnection"),adOpenStatic,adLockReadOnly
            if not (RsTree.BOF or RsTree.EOF) then %>
                <div ID="Out<%= i + 1 %>dd" STYLE="display:None"> <%
                RsTree.MoveFirst
                do while not RsTree.EOF %>
                    &nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<span class="kaitou"><img SRC="../image/mark/ix_leaf.gif" HEIGHT="12" WIDTH="12">&nbsp;&nbsp;<%
                    ' 日付
                    objFormat.Value = RsTree.fields("回答日")
                    objFormat.VarType = VarType(RsTree.fields("回答日"))
                    objFormat.FormatJoken = "YYYY年MM月DD日 HH時NN分"
    
                    ValueChange = ""
                    ValueChange = objFormat.FormatChange %>
                    <%= ValueChange & Kugiri %><%
                    
                    ' タイトル
                    HyojiMaxLen = conTitleLength
                    ConvStrValue = RsTree.fields("ﾀｲﾄﾙ")
                    %>
                    <!-- #include file="../FuncConvStr.inc" -->
                    <%
                    ChildTitleValue = ConvStrValue                  
                    ChildTitleValue = "<a " & "class=""Keijiban""" & " href=" & Application(MyAppSubID & "shosaiURL") & "?code=" & wKey(i) & ">" & ChildTitleValue & "</a>"
                    %>
                    
                    <%= "「" & ChildTitleValue & "」" & Kugiri %><%
                    ' 空白詰め（"..."の３byteを加えて調整）
                    objStringCheck.chkString = ConvStrValue
                    strlength = objStringCheck.chkByte
                    do while (conTitleLength + 3) - strlength > 0 
                        %><%= Kugiri %><%
                        strlength = strlength + 1
                    loop
                    
                    ' 氏名
                    HyojiMaxLen = conShimeiLength
                    ConvStrValue = RsTree.fields("回答者名称")
                    %>
                    <!-- #include file="../FuncConvStr.inc" -->
                    <%
                    Value = ConvStrValue
                    %>
                    <%= Value & Kugiri %><%
                    ' 空白詰め（"..."の３byte分を加えて調整）
                    objStringCheck.chkString = ConvStrValue
                    strlength = objStringCheck.chkByte
                    do while (conShimeiLength + 3) - strlength > 0 
                        %><%= Kugiri %><%
                        strlength = strlength + 1
                    loop
                    
                    %></span><br><%
                    RsTree.MoveNext
                    
                loop%>
                </div><%
            end if
            RsTree.Close
        next %>
    </div><%
    ' ===================================================
    Set Retree = nothing
    Set objFormat = nothing
    Set objStringCheck = nothing
    %>
    <br></td></tr>

    </table>
    </td></tr>
    <div align="center"> 
    <%

    rsList.close
    set rsList = nothing
    
%>
    </table>

</td></tr></table>
</body>
</html>
