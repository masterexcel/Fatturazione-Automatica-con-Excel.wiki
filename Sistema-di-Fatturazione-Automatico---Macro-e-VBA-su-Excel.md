# Lezione Pratica - Macro e VBA su Excel
Questa lezione è un anticipazione del **Corso Excel** che sto preparando, la sua data di rilascio è prevista per l'Aprile del 2016.
In questa **lezione**, adiamo a vedere una **Macro **che esegue la fatturazione in automatico. Ovvero, fa i calcoli, salva e stampa le fatture, tutto in automatico.

## Perché usare Excel?
Tutte le piccole e media azienda hanno sia Excel, sia personale abbastanza qualificato per **eseguire su Excel** almeno le più basilari operazioni di **Data Entry**. Inoltre Excel si può modificare ed adattare alle proprie esigenze, senza **particolari problemi**. Le alternative ad Excel, quando i volumi di vendita salgono, rimangono poche. Non si è più in grado infatti di operare manualmente e si sente l’esigenza di un **software**. I software attualmente in commercio hanno i seguenti svantaggi:

**Se costano poco**, non presentano particolare elasticità e possono non integrarsi con i processi aziendali attuali. **Se invece sono costosi**, è più probabile che siano personalizzabili ed adattabili al cosa specifico della tua azienda, ma non è detto. In altre parole, sono sempre più costosi e mai più efficienti di una Cartella di Lavoro Excel ben fatta. Si adattano poco alle procedure interne dell’azienda. Occorre formare il personale, il che si traduce in un costo (anche solo di tempo), e soprattutto, è un enorme problema quando si intende cambiarli. Il personale non vuole imparare il nuovo software, che non è detto sia un software che richiede l’esecuzione delle stesse procedure adottate in precedenza, è di norma più costoso del precedente. Infine, ovviamente un azienda che sente l’esigenza di adottare un software per la fatturazione, lo fa perché sta crescendo, quindi per quale motivo dovrebbe spendere denaro per adottare un software che o è troppo costoso o lo dovrà cambiare verosimilmente entro pochi mesi? E ripeto, il cambio** è un costo in formazione del personale e adattamento delle procedure, non solo finanziario**.
**Excel, risponde meglio a questa situazione**, è gratuito (o meglio è già installato negli uffici aziendali), è implementabile ed adattabile alle procedure interne dell’azienda, occorre personale esperto per scrivere e modificare il VBA, ma non richiede molto più che un corso di programmazione in VBA e una conoscenza delle procedure aziendali.
## La Cartella di lavoro con Macro
Qui io intendo creare e condividere un file “base”. Ovvero qualcosa che tu possa scaricarti e **adattare al tuo business**. Ovviamente è gratuito. Non occorrono particolari conoscenze per utilizzarlo ma è meglio guardare qualcuno dei miei **tutorial **per sapere come modificarlo ed intervenire sul codice. Ma adesso, abbiamo parlato abbastanza di faccende generiche. Vediamo meglio in maniera più tecnica cosa il file dovrà fare.
### Le Operazioni
Prima di tutto, dato che è per utenti a digiuno di VBA, il file sarà un insieme di **formule dinamiche e Macro in VBA**. Ecco cosa consente di fare:
-	**Inserire i dati del cliente** (nome, numero di partita IVA obbligatori)
-	**Inserire i prodotti** (o servizi) venduti a mano, si potrebbe anche automatizzare, poi lo vedremmo meglio.
-	**Calcolo** delle percentuali IVA, subtotale e totale (con formule dinamiche)
-	La macro eseguirà di seguito: **creazione numero univoco** fattura, **salvataggio in tabella** apposita dei dati rilevanti, **Stampa** della fattura, **salvataggio in pdf** scrivendo nel nome del file il numero della fattura e la data corrente (per archiviazione). 

## Altre Lezioni di Excel
Se non hai capito molto di quello detto finora o se hai capito eccome :) in entrambi i casi puoi **migliorare le tue capacità con Excel**.

Inizia il tuo percorso con un click: [**_MasterExcel.it_**](http://masterexcel.it/)





