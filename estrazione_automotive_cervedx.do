********************************************************************************
* Estrazione automotive - CervedX (traduzione da R a Stata)
* Umbria vs Italia | Codici ATECO: 291000, 292000, 293100, 293201, 293209
********************************************************************************

version 16
clear all
set more off

* (definiti nello script R originale, non usati nei calcoli)
local anno0 2021
local anno1 2025

*===============================================================================
* WORKING DIRECTORY E SETUP OUTPUT
*===============================================================================
global input_dir  "/home/group/main/rdc/private/CERVEDX/dati/csv"
global output_dir "/home/group/main/PGS/Bilanci_CervedX/automotive"

* creazione ricorsiva della cartella di output (mkdir non e' ricorsivo in Stata)
capture mkdir "/home/group/main/PGS/Bilanci_CervedX"
capture mkdir "$output_dir"
display as result "✓ Output directory: $output_dir"

*===============================================================================
* LETTURA UNICA E APPEND DI TUTTI I CSV
*===============================================================================
local files : dir "$input_dir" files "*"
tempfile building
local first 1

foreach f of local files {
    import delimited using "$input_dir/`f'", varnames(1) case(lower) clear

    * --- pulizia per-file, per uniformare i tipi prima dell'append ---

    * codfisc: stringa di 16 caratteri con zeri iniziali (come str_pad in R)
    capture confirm numeric variable codfisc
    if _rc == 0 tostring codfisc, replace format(%016.0f)
    replace codfisc = ("0" * (16 - strlen(codfisc))) + codfisc if strlen(codfisc) < 16

    * ateco07 come stringa (serve per il confronto con i codici a 6 cifre)
    capture confirm numeric variable ateco07
    if _rc == 0 tostring ateco07, replace

    * schema numerico (as.numeric in R)
    capture destring schema, replace force

    * eliminazione dip_ic (se presente nel file)
    capture drop dip_ic

    if `first' == 0 append using `building', force
    save `building', replace
    local first 0
}

use `building', clear
quietly count
display as result "Dataset completo caricato: " r(N) " righe"

*===============================================================================
* CREAZIONE DATASET FILTRATI
*===============================================================================

* Selezione variabili di interesse
keep anno ateco07 c051 c053 c054 c055 c057 c058 c059 c060 c061 c062 c063     ///
     c064 c065 c067 c068 c069 c070 c071 c072 c073 c074 c076 c079 claric     ///
     codfisc codprov codreg d001 d002 d014 databil fattexport ndip_bil      ///
     occ_tot score43 deltaimm deltaimi deltaimt invfatt c015 invatt ateco2

* Umbria (PG=57, TR=58) + Automotive (ateco2=29)
tempfile dati_umbria dati_italia_incl dati_italia_escl

preserve
    keep if inlist(codprov, 57, 58) & ateco2 == 29
    quietly count
    display as result "Aziende Umbria: " r(N)
    save `dati_umbria'
restore

* OPZIONE 1: Italia INTERA (include Umbria)
preserve
    keep if ateco2 == 29
    quietly count
    display as result "Aziende Italia (include Umbria): " r(N)
    save `dati_italia_incl'
restore

* OPZIONE 2: Italia ESCLUDENDO Umbria (confronto "resto d'Italia")
preserve
    keep if ateco2 == 29 & !inlist(codprov, 57, 58)
    quietly count
    display as result "Aziende Italia (esclusa Umbria): " r(N)
    save `dati_italia_escl'
restore

*===============================================================================
* PROGRAMMA DI AGGREGAZIONE (equivalente di agg_totale in R)
*===============================================================================
capture program drop agg_totale
program define agg_totale
    * aggrega il dataset in memoria per anno;
    * collapse (sum) ignora i missing, come sum(..., na.rm=TRUE) in R
    generate byte _one = 1
    collapse (sum) fatt = c051  export = fattexport  valagg = c058           ///
                   occ_tot  _d001 = d001  _d002 = d002  _d014 = d014         ///
                   n_aziende = _one, by(anno)
    * somme separate per evitare NA a livello riga (come nella versione R)
    generate double investim = _d001 + _d002 - _d014
    drop _d001 _d002 _d014
end

* piccolo helper: aggrega e rinomina con suffisso di territorio
capture program drop agg_suffisso
program define agg_suffisso
    args suffisso
    agg_totale
    rename (fatt export valagg occ_tot investim n_aziende) =`suffisso'
end

*===============================================================================
* AGGREGAZIONE TOTALE: Umbria vs Italia (esclusa Umbria)
*===============================================================================
tempfile umbria_tot

use `dati_umbria', clear
agg_suffisso _umbria
save `umbria_tot'

use `dati_italia_escl', clear
agg_suffisso _italia_escl
merge 1:1 anno using `umbria_tot', nogenerate

generate double rapporto_valagg   = valagg_umbria   / valagg_italia_escl
generate double rapporto_fatt     = fatt_umbria     / fatt_italia_escl
generate double rapporto_occ      = occ_tot_umbria  / occ_tot_italia_escl
generate double rapporto_investim = investim_umbria / investim_italia_escl

sort anno
order anno *_umbria *_italia_escl rapporto_*
export excel using "$output_dir/auto_umbria_vs_restaitalia.xlsx",             ///
    firstrow(variables) replace

display as result "✓ Esportato: auto_umbria_vs_restaitalia.xlsx"

*===============================================================================
* VERSIONE ALTERNATIVA: Umbria vs Italia intera (peso dell'Umbria)
*===============================================================================
use `dati_italia_incl', clear
agg_suffisso _italia_incl
merge 1:1 anno using `umbria_tot', nogenerate

generate double peso_valagg = valagg_umbria  / valagg_italia_incl
generate double peso_fatt   = fatt_umbria    / fatt_italia_incl
generate double peso_occ    = occ_tot_umbria / occ_tot_italia_incl

sort anno
order anno *_umbria *_italia_incl peso_*
export excel using "$output_dir/auto_peso_umbria_su_italia.xlsx",             ///
    firstrow(variables) replace

display as result "✓ Esportato: auto_peso_umbria_su_italia.xlsx"

*===============================================================================
* DISAGGREGAZIONE PER SOTTOSETTORI
*===============================================================================
local codici 291000      292000      293100       293201            293209
local nomi   Autoveicoli Carrozzerie Parti_motori Parti_sospensioni Altre_parti

forvalues i = 1/5 {
    local codice : word `i' of `codici'
    local nome   : word `i' of `nomi'

    * conteggi per il log
    use `dati_umbria', clear
    quietly count if ateco07 == "`codice'"
    local n_umbria = r(N)

    use `dati_italia_escl', clear
    quietly count if ateco07 == "`codice'"
    local n_italia = r(N)

    * aggregato Umbria per il sottosettore
    tempfile sub_umbria
    use `dati_umbria', clear
    keep if ateco07 == "`codice'"
    agg_suffisso _umbria
    save `sub_umbria'

    * aggregato Italia (esclusa Umbria) per il sottosettore e unione
    use `dati_italia_escl', clear
    keep if ateco07 == "`codice'"
    agg_suffisso _italia_escl
    merge 1:1 anno using `sub_umbria', nogenerate

    * riempie con 0 dove una categoria non ha dati (values_fill=0 in R)
    foreach v of varlist *_umbria *_italia_escl {
        replace `v' = 0 if missing(`v')
    }

    sort anno
    order anno *_umbria *_italia_escl
    export excel using "$output_dir/`codice'_`nome'.xlsx",                    ///
        firstrow(variables) replace

    display as result "✓ `codice' - `nome' | Umbria: `n_umbria' aziende" ///
        " | Italia esclusa: `n_italia'"
}

display as result "✓✓✓ Estrazione completata!"
display as result "File salvati in: $output_dir"
