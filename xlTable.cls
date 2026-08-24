VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "xlTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'
' https://github.com/VBA-Outils/Gerer-Tables-Parametrage
'
' Fonctions génériques VBA
'
' @license MIT (http://www.opensource.org/licenses/mit-license.php)
'' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '
'
' Copyright (c) 2026, Vincent ROSSET
' All rights reserved.
'
' Redistribution and use in source and binary forms, with or without
' modification, are permitted provided that the following conditions are met:
'     * Redistributions of source code must retain the above copyright
'       notice, this list of conditions and the following disclaimer.
'     * Redistributions in binary form must reproduce the above copyright
'       notice, this list of conditions and the following disclaimer in the
'       documentation and/or other materials provided with the distribution.
'     * Neither the name of the <organization> nor the
'       names of its contributors may be used to endorse or promote products
'       derived from this software without specific prior written permission.
'
' THIS SOFTWARE IS PROVIDED BY THE COPYRIGHT HOLDERS AND CONTRIBUTORS "AS IS" AND
' ANY EXPRESS OR IMPLIED WARRANTIES, INCLUDING, BUT NOT LIMITED TO, THE IMPLIED
' WARRANTIES OF MERCHANTABILITY AND FITNESS FOR A PARTICULAR PURPOSE ARE
' DISCLAIMED. IN NO EVENT SHALL <COPYRIGHT HOLDER> BE LIABLE FOR ANY
' DIRECT, INDIRECT, INCIDENTAL, SPECIAL, EXEMPLARY, OR CONSEQUENTIAL DAMAGES
' (INCLUDING, BUT NOT LIMITED TO, PROCUREMENT OF SUBSTITUTE GOODS OR SERVICES;
' LOSS OF USE, DATA, OR PROFITS; OR BUSINESS INTERRUPTION) HOWEVER CAUSED AND
' ON ANY THEORY OF LIABILITY, WHETHER IN CONTRACT, STRICT LIABILITY, OR TORT
' (INCLUDING NEGligneCE OR OTHERWISE) ARISING IN ANY WAY OUT OF THE USE OF THIS
' SOFTWARE, EVEN IF ADVISED OF THE POSSIBILITY OF SUCH DAMAGE.
' ~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~~ '

'-------------------------------------------------------------------------------------------------------------------------
' Module de classe : xlTable
' Descritpion      : Encapsulage des tableaux structurés (ListObjects)
'-------------------------------------------------------------------------------------------------------------------------

'-------------------------------------------------------------------------------------------------------------------------
' Propriétés :
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | Nom                            | Type               | Description                                                    |
' +--------------------------------+--------------------+----------------------------------------------------------------+
' | ListObject                     | ListObject         | Objet "Tableau structuré"                                      |
' | IsEmpty                        | Boolean            | tableau structuré vide ?                                       |
' | RowByIndexNotFound             | Boolean            | la valeur recherchée par l'index a été trouvée ?               |
' | EndOfRowByIndex                | Boolean            | Fin de la recherche par l'index                                |
' +--------------------------------+--------------------+----------------------------------------------------------------+
'
' Méthodes :
' +--------------------------------+-------------------------------------------------------------------------------------+
' | Nom                            | Description                                                                         |
' +--------------------------------+-------------------------------------------------------------------------------------+
' | delete                         | Effacer le contenu d'un tableau structuré                                           |
' | AutoFit                        | Ajuster les colonnes d'un tableau structuré                                         |
' | Init                           | Initialise un tableau structuré                                                     |
' | AddRow                         | Ajout d'une ligne dans le tableau structuré                                         |
' | AddColumn                      | Ajout d'une colonne dans le tableau structuré                                       |
' | RowByPosition                  | Positionne sur une ligne à partir de sa position                                    |
' | RowByIndex                     | Positionne sur une ligne à partir de l'index                                        |
' | FirstRowByIndex                | Positionne sur la première ligne à partir de l'index                                |
' | NextRowByIndex                 | Positionne sur la ligne suivante à partir de l'index                                |
' | Column                         | Positionne sur une colonne                                                          |
' | ColumnNumber                   | Retourne le numéro de colonne                                                       |
' +--------------------------------+-------------------------------------------------------------------------------------+

Option Explicit
Option Compare Text

' Tableau structuré
Private pTableauStructure As ListObject
' Nom de l'index du tableau structuré
Private pNomIndex As String

' Indicateur de fin de la recherche séquentielle sur l'index
Private pEndOfRowByIndex As Boolean
' Résultat de la recherche d'une clé par l'index
Private pRowByIndexNotFound As Boolean

' Numéro de la première ligne du tableau structuré dans la feuille
Private pPremiereLigneTableauStructure As Long
' Numéro de la première occurrence trouvée lors d'une recherche séquentielle sur l'index
Private pNumeroLignePremiereOcc As Long

' Cellule trouvée lors d'une recherche
Private pCelluleTabStruc As Range

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : ListObject
' Rôle      : pointer sur un tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Property Get ListObject() As ListObject

    Set ListObject = pTableauStructure
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : IsEmpty
' Rôle      : Ligne vide ?
'-------------------------------------------------------------------------------------------------------------------------
Property Get IsEmpty() As Boolean
    
    Dim FirstRow As Range
    
    IsEmpty = (pTableauStructure Is Nothing) Or (pTableauStructure.DataBodyRange Is Nothing)
    
    If pTableauStructure.ListRows.Count = 1 Then
        ' Récupérer la première ligne
        Set FirstRow = pTableauStructure.DataBodyRange.Rows(1)
        ' Tester si toutes les cellules sont vides
        IsEmpty = WorksheetFunction.CountA(FirstRow) = 0
    End If
    
End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : RowByIndexNotFound
' Rôle      : Indicateur de réussite de la recherche d'une ligne par l'index
'-------------------------------------------------------------------------------------------------------------------------
Property Get RowByIndexNotFound() As Boolean
    
    RowByIndexNotFound = pRowByIndexNotFound

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Propriété : EndOfRowByIndex
' Rôle      : Dernière ligne de la recherche par l'index trouvée
'-------------------------------------------------------------------------------------------------------------------------
Property Get EndOfRowByIndex() As Boolean
    
    EndOfRowByIndex = pEndOfRowByIndex

End Property

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : EnsureDataBodyRange
' Rôle      : Garantit que DataBodyRange est initialisé (tableau non "instable")
'-------------------------------------------------------------------------------------------------------------------------
Private Sub EnsureDataBodyRange()
    
    ' Les tableaux structurés Excel ont la particularité d'afficher une première ligne dans la feuille, mais cette ligne n'existe pas forcément dans le tableau structuré.
    ' Si un accès est réalisé sur le tableau structuré vide alors une erreur 91 est retournée. Afin d'éviter cette erreur 91, une ligne est créée dans le tableau structuré.
    If pTableauStructure Is Nothing Then
        Err.Raise -401, "xlTable.EnsureDataBodyRange", "Tableau structuré non initialisé."
    End If

    If pTableauStructure.DataBodyRange Is Nothing Then
        ' Crée une ligne vide pour stabiliser le tableau
        pTableauStructure.ListRows.Add
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : HasColumn
' Rôle      : Vérifie l'existence d'une colonne par son nom
'-------------------------------------------------------------------------------------------------------------------------
Public Function HasColumn(ByVal ColumnName As String) As Boolean
    
    Dim lc As listColumn
    
    HasColumn = False
    If pTableauStructure Is Nothing Then Exit Function

    For Each lc In pTableauStructure.ListColumns
        If StrComp(lc.Name, ColumnName, vbTextCompare) = 0 Then
            HasColumn = True
            Exit Function
        End If
    Next lc
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AddRow
' Rôle      : Ajoute une ligne après une position donnée ou à la fin du tableau
' Paramètre : Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Function AddRow(Optional Position As Long = 0) As xlRow

    Set AddRow = New xlRow

    ' Vérifier que la position est valide
    If Position < 0 Or Position > pTableauStructure.ListRows.Count + 1 And pTableauStructure.ListRows.Count > 0 Then
        Err.Raise -403, "xlTable.RowByPosition", "Position de ligne hors limites."
    End If
    
    ' Si la position n'est pas renseignée (= 0) ou que le tableau est vide
    If Position = 0 Or pTableauStructure.ListRows.Count = 0 Then
        AddRow.Init pTableauStructure.ListRows.Add(), Me
    Else
        AddRow.Init pTableauStructure.ListRows.Add(Position), Me
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AddColumn
' Rôle      : Ajoute une colonne après une position donnée ou après la dernière colonne de droite du tableau
' Paramètre : ColumnName (string)
'             Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AddColumn(ColumnName As String, Optional Position As Long = 0)
  
    Dim Colonne As listColumn
    
    If pTableauStructure Is Nothing Then
        Err.Raise -402, "xlTable.AddColumn", "Tableau structuré non initialisé."
    End If
    
    If Position = 0 Then
        Set Colonne = pTableauStructure.ListColumns.Add()
    Else
        Set Colonne = pTableauStructure.ListColumns.Add(Position)
    End If
    Colonne.Name = ColumnName
  
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : RowByPosition
' Rôle      : Pointer sur la ligne sélectionnée par son numéro dans le tableau
' Paramètre : Position (Long)
'-------------------------------------------------------------------------------------------------------------------------
Public Function RowByPosition(ByVal Position As Long) As xlRow
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange

    If Position < 1 Or Position > pTableauStructure.ListRows.Count Then
        Err.Raise -403, "xlTable.RowByPosition", "Position de ligne hors limites."
    End If
    
    Set RowByPosition = New xlRow
    RowByPosition.Init pTableauStructure.ListRows(Position), Me
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : RowByIndex
' Rôle      : Pointer sur la ligne sélectionnée par son identifiant dans le tableau
' Paramètre : IndexValue (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function RowByIndex(IndexValue As Variant, Optional MatchCase As Boolean = False) As xlRow
    
    ' Effacer les filtres afin de pouvoir utiliser la méthode "Find" qui ne cherche pas dans les lignes masquées
    Call ClearFilters

    Select Case True
        ' Si le nom de l'index du tableau structuré n'est pas renseigné, la recherche ne fonctionne pas
        Case pNomIndex = ""
            Err.Raise -410, "xlTable.RowByIndex", "Le nom de l'index du tableau structuré """ & pTableauStructure.Name & """ n'est pas défini."
        ' Si le tableau structuré est vide alors le résultat est négatif
        Case IsEmpty
            pRowByIndexNotFound = True
            Set RowByIndex = Nothing
        Case Not HasColumn(pNomIndex)
            Err.Raise -411, "xlTable.RowByIndex", "La colonne d'index """ & pNomIndex & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
        Case Else
            ' Vérifie qu'il existe au moins une ligne dans le tableau structuré afin de gérer les premières lignes affichées mais vide pour le tableau structuré
            Call EnsureDataBodyRange
            Set pCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange.Find( _
                                    What:=IndexValue, LookIn:=xlValues, LookAt:=xlWhole, _
                                    SearchOrder:=xlByColumns, SearchDirection:=xlNext, MatchCase:=MatchCase)
            If pCelluleTabStruc Is Nothing Then
                pRowByIndexNotFound = True
                Set RowByIndex = Nothing
            Else
                pRowByIndexNotFound = False
                Set RowByIndex = RowByPosition(pCelluleTabStruc.Row - pPremiereLigneTableauStructure)
            End If
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : FirstRowByIndex
' Rôle      : Recherche la première ligne qui contient une donnée dans l'index du tableau structuré
' Paramètre : IndexValue (String)
'-------------------------------------------------------------------------------------------------------------------------
Public Function FirstRowByIndex(Optional IndexValue As String, Optional MatchCase As Boolean = False) As xlRow
    
    Call ClearFilters

    Select Case True
        Case pNomIndex = ""
            Err.Raise -420, "xlTable.FirstRowByIndex", "Le nom de l'index du tableau structuré """ & pTableauStructure.Name & """ n'est pas défini."
        Case IsEmpty
            pRowByIndexNotFound = True
            Set FirstRowByIndex = Nothing
        Case Not HasColumn(pNomIndex)
            Err.Raise -421, "xlTable.FirstRowByIndex", "La colonne d'index """ & pNomIndex & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
        Case Else
            ' Eviter les erreurs 91 dans les tableaux structurés vides
            Call EnsureDataBodyRange
            Set pCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange
            Set pCelluleTabStruc = pCelluleTabStruc.Find(What:=IndexValue, LookIn:=xlValues, LookAt:=xlWhole, _
                                                        SearchOrder:=xlByColumns, After:=pCelluleTabStruc.Cells(pCelluleTabStruc.Cells.Count), _
                                                        SearchDirection:=xlNext, MatchCase:=MatchCase, SearchFormat:=False)
            If pCelluleTabStruc Is Nothing Then
                pEndOfRowByIndex = True
                Set FirstRowByIndex = Nothing
            Else
                pEndOfRowByIndex = False
                pNumeroLignePremiereOcc = pCelluleTabStruc.Row - pPremiereLigneTableauStructure
                Set FirstRowByIndex = RowByPosition(pNumeroLignePremiereOcc)
            End If
    End Select
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : NextRowByIndex
' Rôle      : Recherche la ligne suivante qui contient une donnée dans l'index du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Function NextRowByIndex() As xlRow
    
    Dim lPosIndex As Long
    
    If pCelluleTabStruc Is Nothing Then
        Err.Raise -422, "xlTable.NextRowByIndex", "NextRowByIndex appelé sans FirstRowByIndex préalable."
    End If
    
    Set pCelluleTabStruc = pTableauStructure.ListColumns(pNomIndex).DataBodyRange.FindNext(After:=pCelluleTabStruc)
    ' La fonction FindNext trouvera toujours une ligne si la 1ère recherche a été exécutée avec succès
    ' Par conséquent, on ne teste pas le résultat de la recherche, cet appel ne doit pas être réalisé si l'appel FirstRowByIndex n'a pas été réalisé
    lPosIndex = pCelluleTabStruc.Row - pPremiereLigneTableauStructure
    ' Si la cellule trouvée correspond à celle trouvée avec FirstRowByIndex alors la recherche est terminée (retour au point de départ)
    If lPosIndex = pNumeroLignePremiereOcc Then
        Set NextRowByIndex = Nothing
        pEndOfRowByIndex = True
    Else
        pEndOfRowByIndex = False
        Set NextRowByIndex = RowByPosition(lPosIndex)
    End If
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Init
' Rôle      : Initialise l'objet ListRow
' Paramètre : NomTableau (String)
'             NomIndex (String)
'             Classeur (Workbook)
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Init(ByVal NomTableau As String, Optional ByVal NomIndex As String, Optional Classeur As Workbook)
  
    Dim wsFeuille As Worksheet, ObjTableauStructure As ListObject
  
    ' Si aucun classeur n'a été passé en paramètre
    If Classeur Is Nothing Then
        ' Parcourt tous les classeurs ouverts
        For Each Classeur In Workbooks
            ' Parcourt toutes les feuilles du classeur
            For Each wsFeuille In Classeur.Worksheets
                ' Parcourt toutes les listes d'objets
                For Each ObjTableauStructure In wsFeuille.ListObjects
                    If StrComp(ObjTableauStructure.Name, NomTableau, vbTextCompare) = 0 Then
                        Set pTableauStructure = ObjTableauStructure
                        pNomIndex = NomIndex
                        pPremiereLigneTableauStructure = ObjTableauStructure.HeaderRowRange.Row
                        Exit Sub
                    End If
                Next ObjTableauStructure
            Next wsFeuille
        Next Classeur
    Else
        For Each wsFeuille In Classeur.Worksheets
            ' Parcourt toutes les listes d'objets
            For Each ObjTableauStructure In wsFeuille.ListObjects
                If StrComp(ObjTableauStructure.Name, NomTableau, vbTextCompare) = 0 Then
                    Set pTableauStructure = ObjTableauStructure
                    pNomIndex = NomIndex
                    pPremiereLigneTableauStructure = ObjTableauStructure.HeaderRowRange.Row
                    Exit Sub
                End If
            Next ObjTableauStructure
        Next wsFeuille
    End If
    
    Err.Raise -400, "xlTable.Init", "Nom de tableau structuré """ & NomTableau & """ non trouvé dans le classeur """ & IIf(Classeur Is Nothing, ActiveWorkbook.Name, Classeur.Name) & """."
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Column
' Rôle      : Pointer sur la colonne dans le tableau dont le numéro / nom correspond à Index
' Paramètre : Index (Variant)
'-------------------------------------------------------------------------------------------------------------------------
Public Function Column(Index As Variant) As xlColumn
    
    ' Eviter les erreurs 91 dans les tableaux structurés vides
    Call EnsureDataBodyRange
    Set Column = New xlColumn
    Column.Init pTableauStructure.ListColumns(Index), Me
    
End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ColumnNumber
' Rôle      : Pointer sur la colonne dans le tableau dont le numéro / nom correspond à Index
' Paramètre : Name (String)
'-------------------------------------------------------------------------------------------------------------------------
Public Function ColumnNumber(Name As String) As Long

    If Not HasColumn(Name) Then
        Err.Raise -430, "xlTable.ColumnNumber", "La colonne """ & Name & """ n'existe pas dans le tableau """ & pTableauStructure.Name & """."
    End If
    ColumnNumber = pTableauStructure.ListColumns(Name).Index

End Function

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : Delete
' Rôle      : Effacer le contenu d'un tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub Delete()

    Call ClearFilters

    If Not pTableauStructure.DataBodyRange Is Nothing Then
        pTableauStructure.DataBodyRange.Delete
    End If

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : AutoFit
' Rôle      : Ajuster les colonne du tableaus structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub AutoFit()
    
    If Not pTableauStructure Is Nothing Then
        pTableauStructure.Range.Columns.AutoFit
    End If
    
End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ClearFilters
' Rôle      : Supprime les filtres du tableau structuré
'-------------------------------------------------------------------------------------------------------------------------
Public Sub ClearFilters()
    
    On Error Resume Next
    If Not pTableauStructure Is Nothing Then
        If Not pTableauStructure.AutoFilter Is Nothing Then
            pTableauStructure.AutoFilter.ShowAllData
        End If
    End If
    On Error GoTo 0

End Sub

'-------------------------------------------------------------------------------------------------------------------------
' Méthode   : ClearFilters
' Rôle      : Copie les données vers un autre tableau structuré identique
'-------------------------------------------------------------------------------------------------------------------------
Public Sub CopyTo(ByVal Target As xlTable)
    
    Dim src As ListObject
    Dim dst As ListObject

    Set src = Me.ListObject
    Set dst = Target.ListObject

    Target.ClearFilters
    Me.ClearFilters

    If src.DataBodyRange Is Nothing Then Exit Sub

    If dst.DataBodyRange Is Nothing Then
        dst.ListRows.Add
    End If

    dst.DataBodyRange.Cells(1, 1).Resize( _
        src.DataBodyRange.Rows.Count, _
        src.DataBodyRange.Columns.Count).Value = src.DataBodyRange.Value

End Sub
