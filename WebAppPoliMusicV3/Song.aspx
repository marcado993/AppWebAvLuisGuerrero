<%@ Page Title="Canciones" Language="C#" MasterPageFile="~/Site.Master" AutoEventWireup="true" CodeBehind="Song.aspx.cs" Inherits="WebAppPoliMusicV3.Song" %>

<asp:Content ID="Content1" ContentPlaceHolderID="MainContent" runat="server">
    <style>
        .song-header { display:flex; gap:.5rem; align-items:center; margin:1.5rem 0 1rem; flex-wrap:wrap; }
        .song-header h2 { margin:0 1rem 0 0; }
        .song-grid { width:100%; border-collapse:collapse; }
        .song-grid th { background:#212529; color:#fff; padding:.6rem .75rem; text-align:left; }
        .song-grid td { padding:.5rem .75rem; border-bottom:1px solid #dee2e6; vertical-align:middle; }
        .song-grid tr:nth-child(even) td { background:#f8f9fa; }
        .song-grid audio { width:260px; height:36px; }
    </style>

    <div class="song-header">
        <h2>Canciones</h2>
        <asp:TextBox ID="txtSearch" runat="server" CssClass="form-control" Width="260px"
            placeholder="Buscar por nombre de canción"></asp:TextBox>
        <asp:Button ID="btnSearch" runat="server" Text="Buscar" CssClass="btn btn-primary" OnClick="btnSearch_Click" />
        <asp:Button ID="btnClear" runat="server" Text="Limpiar" CssClass="btn btn-outline-secondary" OnClick="btnClear_Click" />
    </div>

    <asp:GridView ID="gvSongs" runat="server" AutoGenerateColumns="false" CssClass="song-grid"
        DataKeyNames="ID_SONG" AllowPaging="true" PageSize="10"
        OnPageIndexChanging="gvSongs_PageIndexChanging" GridLines="None"
        EmptyDataText="No se encontraron canciones.">
        <Columns>
            <asp:BoundField DataField="ID_SONG" HeaderText="#" />
            <asp:BoundField DataField="SONG_NAME" HeaderText="Canción" />
            <asp:BoundField DataField="ARTISTS" HeaderText="Artistas" />
            <asp:BoundField DataField="ALBUMS" HeaderText="Álbumes" />
            <asp:BoundField DataField="PLAYS" HeaderText="Reproducciones" />
            <asp:TemplateField HeaderText="Reproducir">
                <ItemTemplate>
                    <audio controls preload="none" src='<%# ResolveUrl(Eval("SONG_PATH").ToString()) %>'>
                        Tu navegador no soporta audio HTML5.
                    </audio>
                </ItemTemplate>
            </asp:TemplateField>
        </Columns>
        <PagerStyle HorizontalAlign="Center" />
    </asp:GridView>

    <asp:Label ID="lblMessage" runat="server" ForeColor="Red" />

    <script>
        // Solo suena una canción a la vez
        document.addEventListener('play', function (e) {
            document.querySelectorAll('audio').forEach(function (a) { if (a !== e.target) a.pause(); });
        }, true);
    </script>
</asp:Content>