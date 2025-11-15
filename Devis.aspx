<%@ Page Language="VB" AutoEventWireup="false" CodeFile="Devis.aspx.vb" Inherits="Devis" %>

<!DOCTYPE html>
<html xmlns="http://www.w3.org/1999/xhtml">
<head runat="server">
    <meta http-equiv="Content-Type" content="text/html; charset=utf-8"/>
    <title>Gestion des Devis</title>
    <style type="text/css">
        body {
            font-family: 'Segoe UI', Tahoma, Geneva, Verdana, sans-serif;
            margin: 0;
            padding: 20px;
            background-color: #f5f5f5;
        }
        .container {
            max-width: 1400px;
            margin: 0 auto;
            background-color: white;
            padding: 20px;
            border-radius: 8px;
            box-shadow: 0 2px 4px rgba(0,0,0,0.1);
        }
        h1 {
            color: #2c3e50;
            border-bottom: 3px solid #3498db;
            padding-bottom: 10px;
        }
        .section {
            margin: 20px 0;
            padding: 15px;
            background-color: #f8f9fa;
            border-radius: 5px;
        }
        .grid-container {
            margin: 20px 0;
        }
    </style>
</head>
<body>
    <form id="form1" runat="server">
        <div class="container">
            <h1>📋 Gestion des Devis</h1>

            <div class="section">
                <h2>Recherche et Filtres</h2>
                <!-- Zone de recherche -->
                <asp:TextBox ID="txtRechercheDevis" runat="server" placeholder="Rechercher un devis..." Width="300px"></asp:TextBox>
                <asp:TextBox ID="txtRechercheAppelProjet" runat="server" placeholder="Rechercher appel/projet..." Width="300px" style="margin-left:10px;"></asp:TextBox>
                <asp:ComboBox ID="cmbAppelProjetSelection" runat="server" Width="250px" style="margin-left:10px;"></asp:ComboBox>
            </div>

            <div class="section">
                <h2>Liste des Devis</h2>
                <!-- Grille principale des devis -->
                <asp:GridView ID="dgvListeDevis" runat="server"
                    AutoGenerateColumns="False"
                    CssClass="grid-view"
                    Width="100%"
                    AllowPaging="True"
                    PageSize="20"
                    AllowSorting="True">
                    <HeaderStyle BackColor="#3498db" ForeColor="White" Font-Bold="True" />
                    <AlternatingRowStyle BackColor="#f2f2f2" />
                </asp:GridView>
            </div>

            <div class="section">
                <h2>Détails du Devis</h2>
                <!-- Informations du devis sélectionné -->
                <table style="width:100%;">
                    <tr>
                        <td>Numéro Devis:</td>
                        <td><asp:TextBox ID="txtNumeroDevis" runat="server" ReadOnly="True"></asp:TextBox></td>
                        <td>Date:</td>
                        <td><asp:TextBox ID="txtDateDevis" runat="server"></asp:TextBox></td>
                    </tr>
                    <tr>
                        <td>Client:</td>
                        <td colspan="3"><asp:TextBox ID="txtClient" runat="server" Width="90%"></asp:TextBox></td>
                    </tr>
                    <tr>
                        <td>Téléphone:</td>
                        <td><asp:TextBox ID="txtTelephone" runat="server"></asp:TextBox></td>
                        <td>Email:</td>
                        <td><asp:TextBox ID="txtEmail" runat="server"></asp:TextBox></td>
                    </tr>
                </table>
            </div>

            <div class="section">
                <h2>Lignes du Devis</h2>
                <!-- Section pour les lignes du devis -->
                <asp:Label ID="txtNomSection" runat="server" Text="" Font-Bold="True"></asp:Label>
                <asp:GridView ID="dgvLignesDevis" runat="server"
                    AutoGenerateColumns="False"
                    Width="100%">
                    <HeaderStyle BackColor="#2ecc71" ForeColor="White" Font-Bold="True" />
                    <AlternatingRowStyle BackColor="#f2f2f2" />
                </asp:GridView>
            </div>

            <div class="section">
                <h2>Actions</h2>
                <!-- Boutons d'action -->
                <asp:Button ID="btnNouveau" runat="server" Text="➕ Nouveau" CssClass="btn" />
                <asp:Button ID="btnModifier" runat="server" Text="✏️ Modifier" CssClass="btn" />
                <asp:Button ID="btnEnregistrer" runat="server" Text="💾 Enregistrer" CssClass="btn" />
                <asp:Button ID="btnSupprimer" runat="server" Text="🗑️ Supprimer" CssClass="btn" />
                <asp:Button ID="btnAnnuler" runat="server" Text="❌ Annuler" CssClass="btn" />
                <asp:Button ID="btnImprimerPDF" runat="server" Text="🖨️ Imprimer PDF" CssClass="btn" />
                <asp:Button ID="btnCreerFacture" runat="server" Text="📄 Créer Facture" CssClass="btn" />
            </div>

            <div class="section">
                <asp:Label ID="lblCompteurTest" runat="server" Text="" Font-Bold="True" ForeColor="#2ecc71"></asp:Label>
            </div>
        </div>
    </form>
</body>
</html>
