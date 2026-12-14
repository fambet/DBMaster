SELECT
  NComunicato.*
FROM
  NComunicato
  INNER JOIN GareLocalità ON NComunicato.IdgaraLocalità = GareLocalità.IdgaraLocalità
WHERE
  (
    (
      (GareLocalità.IdLocalità) = [Forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
