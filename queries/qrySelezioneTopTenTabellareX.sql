PARAMETERS [forms]![ImpostaLocalitàMeeting]![CercaLocalità] Long;
TRANSFORM
  Max(
    qrySelezioneTopTenTabellare.PuntiTab
  ) AS MaxDiPuntiTab
SELECT
  qrySelezioneTopTenTabellare.TipoAtleta,
  qrySelezioneTopTenTabellare.Sesso,
  qrySelezioneTopTenTabellare.Società,
  qrySelezioneTopTenTabellare.Atleta,
  Sum(
    qrySelezioneTopTenTabellare.PuntiTab
  ) AS Totale
FROM
  qrySelezioneTopTenTabellare
GROUP BY
  qrySelezioneTopTenTabellare.TipoAtleta,
  qrySelezioneTopTenTabellare.Sesso,
  qrySelezioneTopTenTabellare.Società,
  qrySelezioneTopTenTabellare.Atleta
PIVOT
  qrySelezioneTopTenTabellare.Gara;
