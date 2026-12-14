DELETE Ricevute.*,
RicevuteT2.Idlocalità,
RicevuteT2.CodSocietà,
RicevuteT2.Staffetta,
RicevuteT2.DescIscrizione,
Ricevute.Idlocalità
FROM
  Ricevute
  LEFT JOIN RicevuteT2 ON (
    Ricevute.Idlocalità = RicevuteT2.Idlocalità
  )
  AND (
    Ricevute.CodSocietà = RicevuteT2.CodSocietà
  )
  AND (
    Ricevute.DescIscrizione = RicevuteT2.DescIscrizione
  )
  AND (
    Ricevute.Staffetta = RicevuteT2.Staffetta
  )
WHERE
  (
    (
      (RicevuteT2.Idlocalità) Is Null
    )
    AND (
      (RicevuteT2.CodSocietà) Is Null
    )
    AND (
      (RicevuteT2.Staffetta) Is Null
    )
    AND (
      (RicevuteT2.DescIscrizione) Is Null
    )
    AND (
      (Ricevute.Idlocalità) = [forms]![ImpostaLocalitàMeeting]![CercaLocalità]
    )
  );
