UPDATE
  ImportaIscrizioni
SET
  ImportaIscrizioni.CodiceAtleta = StrConv([CodiceAtleta], 1),
  ImportaIscrizioni.Atleta = StrConv([Atleta], 3),
  ImportaIscrizioni.Sesso = StrConv([Sesso], 1),
  ImportaIscrizioni.Cognome = StrConv([Cognome], 1),
  ImportaIscrizioni.Nome = StrConv([Nome], 1),
  ImportaIscrizioni.CodSocietà = StrConv([CodSocietà], 1),
  ImportaIscrizioni.CodiceRegione = StrConv([CodiceRegione], 1);
