SELECT
  LinkWebAggiuntivi.LinkDesc,
  LinkWebAggiuntivi.LinkPath,
  LinkWebAggiuntivi.Percorso,
  LinkWebAggiuntivi.IdLocalità
FROM
  LinkWebAggiuntivi
WHERE
  (
    (
      (LinkWebAggiuntivi.IdLocalità) = [forms]![LocalitàDati]![IdLocalità]
    )
  );
