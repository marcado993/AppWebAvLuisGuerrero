<%@ Page Language="C#" AutoEventWireup="true" CodeBehind="Song.aspx.cs" Inherits="WebAppPoliMusicV2.Song" %>

<!DOCTYPE html>

<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <title>PoliMusic - Songs</title>
    <style type="text/css">
        body { margin: 0; font-family: Segoe UI, Arial, sans-serif; background: #121212; color: #f1f1f1; }
        .topbar { display: flex; align-items: center; justify-content: space-between; padding: 14px 32px; background: #1db954; color: #04210f; }
        .topbar h1 { margin: 0; font-size: 22px; letter-spacing: .5px; }
        .topbar a { color: #04210f; font-weight: 600; text-decoration: none; margin-left: 18px; }
        .content { max-width: 1000px; margin: 28px auto; padding: 0 20px; }
        .content h2 { margin: 0 0 14px 0; }
        .search { margin-bottom: 16px; }
        .search input[type=text] { padding: 8px 10px; width: 280px; border: 1px solid #333; border-radius: 4px; background: #1e1e1e; color: #fff; }
        .search input[type=submit] { padding: 8px 16px; border: 0; border-radius: 4px; background: #1db954; color: #04210f; font-weight: 600; cursor: pointer; }
        .grid { width: 100%; border-collapse: collapse; background: #181818; }
        .grid th { background: #282828; color: #b3b3b3; text-align: left; padding: 10px 12px; font-size: 13px; text-transform: uppercase; letter-spacing: .6px; }
        .grid td { padding: 10px 12px; border-bottom: 1px solid #262626; vertical-align: middle; }
        .grid tr:hover td { background: #222; }
        .grid audio { width: 280px; height: 34px; }
        .msg { color: #ff6b6b; margin-top: 12px; display: block; }
    </style>
</head>
<body>
    <form id="formSong" runat="server">
        <div class="topbar">
            <h1>&#9835; PoliMusic</h1>
            <div>
                <asp:Label ID="lblUser" runat="server"></asp:Label>
                <a href="Logout.aspx">Logout</a>
            </div>
        </div>
        <div class="content">
            <h2>Songs</h2>
            <div class="search">
                <asp:TextBox ID="txtSearch" runat="server" placeholder="Search by song name"></asp:TextBox>
                <asp:Button ID="btnSearch" runat="server" Text="Search" OnClick="btnSearch_Click" />
                <asp:Button ID="btnClear" runat="server" Text="Clear" OnClick="btnClear_Click" />
            </div>
            <asp:GridView ID="gvSongs" runat="server" AutoGenerateColumns="False" CssClass="grid" GridLines="None"
                DataKeyNames="ID_SONG" AllowPaging="True" PageSize="10" OnPageIndexChanging="gvSongs_PageIndexChanging"
                EmptyDataText="No songs found.">
                <Columns>
                    <asp:BoundField DataField="ID_SONG" HeaderText="#" />
                    <asp:BoundField DataField="SONG_NAME" HeaderText="Song" />
                    <asp:BoundField DataField="ARTISTS" HeaderText="Artists" />
                    <asp:BoundField DataField="ALBUMS" HeaderText="Albums" />
                    <asp:BoundField DataField="PLAYS" HeaderText="Plays" />
                    <asp:TemplateField HeaderText="Play">
                        <ItemTemplate>
                            <audio controls="controls" preload="none" src='<%# ResolveUrl(Eval("SONG_PATH").ToString()) %>'>
                                Your browser does not support the audio element.
                            </audio>
                        </ItemTemplate>
                    </asp:TemplateField>
                </Columns>
            </asp:GridView>
            <asp:Label ID="lblMessage" runat="server" CssClass="msg"></asp:Label>
        </div>
    </form>
    <script type="text/javascript">
        // only one song at a time
        document.addEventListener('play', function (e) {
            var list = document.getElementsByTagName('audio');
            for (var i = 0; i < list.length; i++) {
                if (list[i] !== e.target) { list[i].pause(); }
            }
        }, true);
    </script>
</body>
</html>
