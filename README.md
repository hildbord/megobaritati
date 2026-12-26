# მეგობარი თათი · Friendly Paw

ცხოველის საკვების ონლაინ მაღაზია, მიწოდება თბილისის შემოგარენში (სამხრეთი და აღმოსავლეთი), ორშაბათს, ოთხშაბათს და შაბათს.

- `index.html`: საიტი (ქართული და ინგლისური). ფოტოსთვის იმავე საქაღალდეში ჩადე `photo.jpg`.
- `apps-script/Code.gs`: Google Sheet-ის სკრიპტი. საიტი აქედან კითხულობს პარამეტრებს და აქ წერს შეკვეთებს.

## სკრიპტის ჩართვა (ერთხელ, ჯობს კომპიუტერიდან)

1. გახსენი ცხრილი „მეგობარი თათი: მართვა და შეკვეთები“.
2. მენიუდან: Extensions › Apps Script.
3. წაშალე იქ არსებული კოდი და ჩასვი `apps-script/Code.gs`-ის შიგთავსი. შეინახე.
4. Deploy › New deployment › Select type: Web app. „Execute as“: Me. „Who has access“: Anyone. Deploy.
5. Google ნებართვას გკითხავს (ცხრილის წაკითხვა-ჩაწერა და ელფოსტის გაგზავნა). Advanced › Go to project › Allow.
6. დაკოპირე „Web app URL“ (იწყება https://script.google.com/macros/s/ ...).
7. URL ჩაისმება `index.html`-ში, `API_URL`-ის ბრჭყალებში.

სკრიპტის განახლებისას: Deploy › Manage deployments › Edit › Version: New version › Deploy (URL იგივე რჩება).

შეხსენებები: ჩართე ცხრილში „მყიდველისთვის ელფოსტა“ და Apps Script-ში ერთხელ გაუშვი ფუნქცია `setupDailyReminder`.
