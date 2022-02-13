### **Age range** - *Texto*

**Descripción**: Variable original *How old are you?* renombrada

### **Country** - *Geográfica* 

**Descripción:** Construida a partir de la variable original *Country*, contiene el nombre estandarizado del país en que trabaja la persona. Si no se puede identificar el país correctamente a partir de la información, toma como valor "Undefined".

**Paso a paso:**
1. Procesamiento manual en Excel:

   a. Se descarga el archivo a Microsoft Excel.

   b. Se extrae la lista de entradas únicas para el campo *Country* usando la función UNIQUE().

   c. Se define un nombre estandarizado para cada país (p.e. "USA", "UK", "Canada", etc.).

   d. Para cada elemento de la lista, se asigna uno de los nombres estandarizados o "Undefined", según corresponda. Respuestas incoherentes o 
      incorrectas como "California", "San Francisco", "Contracts", "currently finance", etc. se asigna el valor de Undefined. Los países del Reino Unido, 
      se asocian con el valor "United Kingdom".

   e. Con base en las asociaciones, se genera una lista de variantes para cada uno de los nombres estandarizados a usar en el script para transformar la 
      variable.

2. Script en Google Data Studio:

   a. Se renombra la variable *Country* original a *Country - Dirty*.

   b. Se crea una nueva variable *Country* a través del siguiente script:

   ```
   CASE
   WHEN TRIM(LOWER(Country - Dirty)) IN ('america', 'the united states', 'the us', 'u. s', 'u. s.', 'u.a.', 'u.s', 'u.s.', 'u.s.a', 'u.s.a.', 'u.s>', 
   'u.sa', 'ua', 'uae', 'uniited states', 'unite states', 'united  states', 'united sates', 'united sates of america', 'united stares', 'united state', 
   'united state of america', 'united statea', 'united stated', 'united stateds', 'united statees', 'united states', 'united states (i work from home and 
   my clients are all over the us/canada/pr', 'united states is america', 'united states of america', 'united states of american', 'united states of 
   americas', 'united states- puerto rico', 'united statesp', 'united statew', 'united statss', 'united stattes', 'united statues', 'united status', 
   'united statws', 'united sttes', 'unitedstates', 'uniteed states', 'unitef stated', 'uniter statez', 'unites states', 'unitied states', 'uniyed 
   states', 'uniyes states', 'unted states', 'untied states', 'us', 'us of a', 'usa', 'usa tomorrow', 'usa-- virgin islands', 'usa, but for foreign 
   gov\'t', 'usaa', 'usab', 'usat', 'usd', 'uss', '🇺🇸') THEN "USA"
   WHEN TRIM(LOWER(Country - Dirty)) IN ('britain', 'england', 'england, gb', 'england, uk', 'england, uk.', 'england, united kingdom', 'england/uk', 
   'englang', 'great britain', 'northern ireland', 'northern ireland, united kingdom', 'scotland', 'scotland, uk', 'u.k', 'u.k.', 'u.k. (northern 
   england)', 'uk', 'uk (england)', 'uk (northern ireland)', 'uk for u.s. company', 'uk, but for globally fully remote company', 'uk, remote', 'united 
   kindom', 'united kingdom', 'united kingdom (england)', 'united kingdom.', 'united kingdomk', 'unites kingdom', 'wales', 'wales (uk)', 'wales (united 
   kingdom)', 'wales, uk') THEN "UK"
   WHEN TRIM(LOWER(Country - Dirty)) IN ('africa', 'united y', 'california', 'i.s.', 'is', 'isa', 'jersey, channel islands', 'san francisco', 'uxz', 
   'virginia', 'contracts', 'bonus based on meeting yearly goals set w/ my supervisor', 'for the united states government, but posted overseas', 
   'hartford', '$2,175.84/year is deducted for benefits', 'argentina but my org is in thailand', 'currently finance', 'i am located in canada but i work 
   for a company in the us', 'i earn commission on sales. if i meet quota, i\'m guaranteed another 16k min. last year i earned an additional 27k. it\'s 
   not uncommon for people in my space to earn 100k+ after commission.', 'i was brought in on this salary to help with the ehr and very quickly was 
   promoted to current position but compensation was not altered.', 'i work for a uae-based organization, though i am personally in the us.', 'i work for 
   an us based company but i\'m from argentina.', 'international', 'n/a (remote from wherever i want)', 'na', 'policy', 'remote', 'remote (philippines)', 
   'us govt employee overseas, country withheld', 'usa (company is based in a us territory, i work remote)', 'we don\'t get raises, we get quarterly 
   bonuses, but they periodically asses income in the area you work, so i got a raise because a 3rd party assessment showed i was paid too little for the 
   area we were located', 'worldwide (based in us but short term trips aroudn the world)', 'y', 'global', 'europe', 'catalonia') THEN 'Undefined'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('can', 'canad', 'canada', 'canadá', 'canada and usa', 'canada, ottawa, ontario', 'canadw', 'canda', 'csnada') 
   THEN 'Canada'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('aotearoa new zealand', 'from new zealand but on projects across apac', 'new zealand', 'new zealand aotearoa', 
   'nz') THEN 'New Zealand'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('nederland', 'netherlands', 'nl', 'the netherlands') THEN 'Netherlands'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('australi', 'australia', 'australian') THEN 'Australia'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('czech republic', 'czechia') THEN 'Czech Republic'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('brasil', 'brazil') THEN 'Brazil'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('danmark', 'denmark') THEN 'Denmark'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('hong kong', 'hong konh') THEN 'Hong Kong'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('japan', 'japan, us gov position') THEN 'Japan'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('mexico', 'méxico') THEN 'Mexico'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('austria', 'austria, but i work remotely for a dutch/british company') THEN 'Austria'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('china', 'mainland china') THEN 'China'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('italy', 'italy (south)') THEN 'Italy'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('luxembourg', 'luxemburg') THEN 'Luxembourg'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('pakistan', 'company in germany. i work from pakistan.') THEN 'Pakistan'
   WHEN TRIM(LOWER(Country - Dirty)) IN ('romania', 'from romania, but for an us based company') THEN 'Romania'
   ELSE CONCAT(UPPER(LEFT_TEXT(TRIM(LOWER(Country - Dirty)), 1)), SUBSTR(TRIM(LOWER(Country - Dirty)), 2, 900))
   END
   ```

   c. Cambiar el tipo de variable a geográfica

### **City** - *Geográfica* 

**Descripción:** Construida a partir de la variable original *City*, contiene el nombre estandarizado de la ciudad en que trabaja la persona.

**Paso a paso:** Aunque se podría aplicar un procedimiento similar al utilizado para limpiar la variable *Country*, por limitaciones de tiempo, y dado el número tan alto de ciudades, únicamente se estandariza el uso de mayúsculas y se eliminan los espacios al inicio y al final de los registros, cambiando el nombre de la variable original a *City - Dirty* y utilizando el siguiente script:

```
CONCAT(UPPER(LEFT_TEXT(TRIM(LOWER(City - Dirty)), 1)), SUBSTR(TRIM(LOWER(City - Dirty)), 2, 900))
```

### **Currency** - *Texto* 

**Descripción:** Construida a partir de las variables originales *Currency* y *Currency - other*, contiene el nombre estandarizado de la moneda en la que están expresados el salario y las compensaciones adicionales.

**Paso a paso:**

Se sigue un procedimiento similar al aplicado para limpiar la información de los países, resultando en el siguiente script para construir la variable:

```
CASE
WHEN TRIM(LOWER(Currency - other)) IN ('ils/nis', 'nis (new israeli shekel)', 'ils (shekel)', 'israeli shekels', 'ils') THEN 'ILS'
WHEN TRIM(LOWER(Currency - other)) IN ('php', 'philippine peso', 'philippine peso (php)', 'php (philippine peso)', 'philippine pesos') THEN 'PHP'
WHEN TRIM(LOWER(Currency - other)) IN ('peso argentino', 'argentinian peso (ars)', 'argentine peso', 'ars') THEN 'ARS'
WHEN TRIM(LOWER(Currency - other)) IN ('pln (polish zloty)', 'polish złoty', 'pln', 'pln (zwoty)') THEN 'PLN'
WHEN TRIM(LOWER(Currency - other)) IN ('american dollars', 'equity', 'usd', 'us dollar') THEN 'USD'
WHEN TRIM(LOWER(Currency - other)) IN ('aud australian', 'aud', 'australian dollars') THEN 'AUD'
WHEN TRIM(LOWER(Currency - other)) IN ('thai  baht', 'thb', 'thai baht') THEN 'THB'
WHEN TRIM(LOWER(Currency - other)) IN ('brl', 'br$', 'brl (r$)') THEN 'BRL'
WHEN TRIM(LOWER(Currency - other)) IN ('cny', 'china rmb', 'rmb (chinese yuan)') THEN 'CNY'
WHEN TRIM(LOWER(Currency - other)) IN ('krw (korean won)', 'krw', 'korean won') THEN 'KRW'
WHEN TRIM(LOWER(Currency - other)) IN ('dkk', 'danish kroner', 'dkk') THEN 'DKK'
WHEN TRIM(LOWER(Currency - other)) IN ('inr', 'indian rupees', 'inr (indian rupee)') THEN 'INR'
WHEN TRIM(LOWER(Currency - other)) IN ('czk', 'czech crowns') THEN 'CZK'
WHEN TRIM(LOWER(Currency - other)) IN ('eur', 'euro') THEN 'EUR'
WHEN TRIM(LOWER(Currency - other)) IN ('mexican pesos', 'mxn') THEN 'MXN'
WHEN TRIM(LOWER(Currency - other)) IN ('nok', 'norwegian kroner (nok)') THEN 'NOK'
WHEN TRIM(LOWER(Currency - other)) IN ('myr', 'rm') THEN 'MYR'
WHEN TRIM(LOWER(Currency - other)) IN ('taiwanese dollars', 'ntd') THEN 'TWD'
WHEN TRIM(LOWER(Currency - other)) IN ('idr') THEN 'IDR'
WHEN TRIM(LOWER(Currency - other)) IN ('sgd') THEN 'SGD'
WHEN TRIM(LOWER(Currency - other)) IN ('bdt') THEN 'BDT'
WHEN TRIM(LOWER(Currency - other)) IN ('cad') THEN 'CAD'
WHEN TRIM(LOWER(Currency - other)) IN ('cop') THEN 'COP'
WHEN TRIM(LOWER(Currency - other)) IN ('chf') THEN 'CHF'
WHEN TRIM(LOWER(Currency - other)) IN ('gbp') THEN 'GBP'
WHEN TRIM(LOWER(Currency - other)) IN ('croatian kuna') THEN 'HRK'
WHEN TRIM(LOWER(Currency - other)) IN ('lkr') THEN 'LRK'
WHEN TRIM(LOWER(Currency - other)) IN ('nzd') THEN 'NZD'
WHEN TRIM(LOWER(Currency - other)) IN ('sar') THEN 'SAR'
WHEN TRIM(LOWER(Currency - other)) IN ('sek') THEN 'SEK'
WHEN TRIM(LOWER(Currency - other)) IN ('try') THEN 'TRY'
WHEN TRIM(LOWER(Currency - other)) IN ('ttd') THEN 'TTD'
WHEN TRIM(LOWER(Currency - other)) IN ('zar') THEN 'ZAR'
WHEN TRIM(LOWER(Currency - other)) IS null AND TRIM(LOWER(Country - Dirty)) IN ('malaysia') THEN 'MYR'
WHEN TRIM(LOWER(Currency - other)) IS null AND TRIM(LOWER(Country - Dirty)) IN ('united states', 'usa') THEN 'USD'
ELSE Currency - Dirty
END
```
En este caso, la variable *Currency - Dirty* hace referencia a la variable original *Currency*. Para el caso de los registros que tienen valores vacíos en el campo *Currency - other*, se utiliza el país para deducir la moneda. Para la codificación de la moneda se utiliza la [codificación ISO](https://docs.1010data.com/1010dataReferenceManual/DataTypesAndFormats/currencyUnitCodes.html)

### **Annual salary (COP)** - *Numérica* 

**Descripción:** Representa el salario anual de la persona, convertido a pesos colombianos.

**Paso a paso:**
1. Se buscan las tasas de cambio de cada moneda usando la función de convertidor de monedas de Google (se digita en el buscador "usd to cop", "cad to cop", "hrk to cop", etc.). Para efectos de este ejercicio, se tomaron las tasas de cambio del 10 de febrero de 2022.
2. Se convierten los salarios anuales a pesos colombianos, aplicando cada una de las tasas de cambio con el siguiente script:
```
CASE
WHEN Currency = "USD" THEN Annual salary * 3918.84
WHEN Currency = "CAD" THEN Annual salary * 3108.74
WHEN Currency = "GBP" THEN Annual salary * 5343.05
WHEN Currency = "EUR" THEN Annual salary * 4501.6
WHEN Currency = "AUD/NZD" THEN Annual salary * 2709.695
WHEN Currency = "SEK" THEN Annual salary * 420.63
WHEN Currency = "CHF" THEN Annual salary * 4234.23
WHEN Currency = "JPY" THEN Annual salary * 33.77
WHEN Currency = "ZAR" THEN Annual salary * 260.58
WHEN Currency = "DKK" THEN Annual salary * 604.99
WHEN Currency = "MYR" THEN Annual salary * 936.74
WHEN Currency = "NOK" THEN Annual salary * 443.86
WHEN Currency = "INR" THEN Annual salary * 51.88
WHEN Currency = "BRL" THEN Annual salary * 746.42
WHEN Currency = "AUD" THEN Annual salary * 2806.52
WHEN Currency = "SGD" THEN Annual salary * 2912.42
WHEN Currency = "ILS" THEN Annual salary * 1217.63
WHEN Currency = "PLN" THEN Annual salary * 993.22
WHEN Currency = "PHP" THEN Annual salary * 76.17
WHEN Currency = "CZK" THEN Annual salary * 183.69
WHEN Currency = "ARS" THEN Annual salary * 37.2
WHEN Currency = "KRW" THEN Annual salary * 3.27
WHEN Currency = "NZD" THEN Annual salary * 2612.87
WHEN Currency = "CNY" THEN Annual salary * 616.74
WHEN Currency = "MXN" THEN Annual salary * 192.75
WHEN Currency = "HKD" THEN Annual salary * 505.06
WHEN Currency = "THB" THEN Annual salary * 119.75
WHEN Currency = "TWD" THEN Annual salary * 140.76
WHEN Currency = "IDR" THEN Annual salary * 0.27
WHEN Currency = "TRY" THEN Annual salary * 290.33
WHEN Currency = "BDT" THEN Annual salary * 45.6
WHEN Currency = "HRK" THEN Annual salary * 594.05
WHEN Currency = "SAR" THEN Annual salary * 1044.54
WHEN Currency = "LRK" THEN Annual salary * 19.32
WHEN Currency = "TTD" THEN Annual salary * 576.85
WHEN Currency = "COP" THEN Annual salary
END
```

### **Other monetary compensation (COP)** - *Numérica* 

**Descripción:** Representa las compensaciones monetarias adicionales de la persona, convertido a pesos colombianos.

**Paso a paso:** Igual que el procedimiento aplicado para el cálculo del salario anual en pesos, pero utilizando la variable *Other monetary comp*

### **Total income (COP)** - *Numérica*

**Descripción:** Representa los ingresos totales anuales (salario + compensaciones monetarias adicionales) en pesos colombianos.

**Paso a paso:** Sumar *Annual salary (COP)* y *Other monetary compensation (COP)*. Hay que tener en cuenta que la variable que almacena otras compensaciones monetarias puede ser nula si la persona dejó este campo en blanco al responder la encuesta:

```
CASE
WHEN Other monetary compensation (COP) IS null THEN Annual salary (COP)
ELSE Annual salary (COP) + Other monetary compensation (COP)
END
```

### **YOE Hierarchy** - *Numérica*

**Descripción:** Variable auxiliar para ordenar las categorías de años de experiencia.

**Paso a paso:** Creada a partir del siguiente script:

```
CASE
WHEN Overall years of professional experience = '1 year or less' THEN 1
WHEN Overall years of professional experience = '2 - 4 years' THEN 2
WHEN Overall years of professional experience = '5-7 years' THEN 3
WHEN Overall years of professional experience = '8 - 10 years' THEN 4
WHEN Overall years of professional experience = '11 - 20 years' THEN 5
WHEN Overall years of professional experience = '21 - 30 years' THEN 6
WHEN Overall years of professional experience = '31 - 40 years' THEN 7
WHEN Overall years of professional experience = '41 years or more' THEN 8
END
```

### **Gender Hierarchy** - *Numérica*

**Descripción:** Variable auxiliar para ordenar las categorías de género.

**Paso a paso:** Creada a partir del siguiente script:

```
CASE
WHEN Gender = 'Man' THEN 1
WHEN Gender = 'Woman' THEN 2
WHEN Gender = 'Non-binary' THEN 3
WHEN Gender = 'Other or prefer not to answer' THEN 4
WHEN Gender = 'Prefer not to answer' THEN 5
ELSE 6
END
```