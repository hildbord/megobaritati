# მეგობარი თათი · Friendly Paw

ცხოველის საკვების ონლაინ მაღაზია თბილისში.

- `index.html`: საიტი (ქართული და ინგლისური). ფოტოსთვის საქაღალდეში ჩადე `photo.jpg`.
- `apps-script/Code.gs`: Google Sheet-ის სკრიპტი. საიტი აქედან კითხულობს პარამეტრებს და აქ წერს შეკვეთებს.

## სკრიპტის ჩართვა (ერთხელ)

1. გახსენი ცხრილი „მეგობარი თათი: მართვა და შეკვეთები“.
2. მენიუდან: Extensions › Apps Script.
3. წაშალე იქ არსებული კოდი და ჩასვი `apps-script/Code.gs`-ის შიგთავსი. შეინახე.
4. Deploy › New deployment › Web app. „Execute as“: Me. „Who has access“: Anyone. Deploy.
5. Google ნებართვას გკითხავს (ცხრილის წაკითხვა-ჩაწერა და ელფოსტის გაგზავნა). დაეთანხმე.
6. დაკოპირე „Web app URL“ და ჩასვი `index.html`-ში, `API_URL`-ის ბრჭყალებში.
7. შეხსენებების ჩასართავად Apps Script-ში აირჩიე ფუნქცია `setupDailyReminder` და დააჭირე Run.

სკრიპტის განახლებისას: Deploy › Manage deployments › Edit › Version: New version.
