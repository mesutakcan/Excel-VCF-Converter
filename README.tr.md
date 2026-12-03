[![GitHub release](https://img.shields.io/github/v/release/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/releases)
[![GitHub downloads](https://img.shields.io/github/downloads/mesutakcan/Excel-VCF-Converter/total)](https://github.com/mesutakcan/Excel-VCF-Converter/releases)
[![License](https://img.shields.io/github/license/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/blob/main/LICENSE)
[![GitHub issues](https://img.shields.io/github/issues/mesutakcan/Excel-VCF-Converter)](https://github.com/mesutakcan/Excel-VCF-Converter/issues)
[![GitHub stars](https://img.shields.io/github/stars/mesutakcan/Excel-VCF-Converter?style=social)](https://github.com/mesutakcan/Excel-VCF-Converter/stargazers)
[![GitHub forks](https://img.shields.io/github/forks/mesutakcan/Excel-VCF-Converter?style=social)](https://github.com/mesutakcan/Excel-VCF-Converter/forks)

[Türkçe](README.tr.md) | [English](README.md)

# Excel-VCF-Converter

Excel-VCF-Converter, kişileri bir çalışma sayfasında yönetmek ve vCard (`.vcf`) veya CSV dosyalarıyla alışveriş yapmak için tasarlanmış, makro etkin bir Microsoft Excel çalışma kitabıdır. VCF kişilerini **Data** sayfasına aktarır ve kişileri vCard 3.0 veya CSV (Google Kişiler, Outlook, Apple / iCloud) biçiminde dışa aktarır.

![Excel-VCF-Converter](docs/excel-vcf-converter.png)

## v4.0'daki Yenilikler

- Ayarlar'a beş seçilebilir hedef sunan **Dışa aktarma formatı** eklendi: **vCard 3.0 (Standart)**, **Google Kişiler (CSV)**, **Google Kişiler (vCard 3.0)**, **Outlook (CSV)** ve **Apple / iCloud (vCard 3.0)**.
- **Google Kişiler (CSV)**, resmi Google Kişiler içe aktarma şablonuna uygun sütunlarla (`Name Prefix`..`Labels`), dinamik çoklu yuvalarla (`Phone 1..N`, `E-mail 1..N`, `Address 1..N`, `Website 1..N`), `Custom Field 1..N` alanlarıyla ve ` ::: ` ayırıcılı `Labels` yapısıyla çıktı üretir.
- **Google Kişiler (vCard 3.0)** ve **Apple / iCloud (vCard 3.0)**, `X-ABShowAs:COMPANY`, `EMAIL` parametreleri ve `itemN` / `X-ABLabel` özelliklerini ilgili platforma göre uyarlar; Google dışa aktarımlarında tek dosyada 3.000 kişi aşıldığında uyarı verir.
- **Outlook (CSV)**, Outlook uyumlu sütunlar ve UTF-8 BOM ile çıktı üretir; sığmayan ek değerleri `Notes` alanına ekler.

## v3.0'daki Yenilikler

- Ortak telefon numarası veya e-posta adresi ile uyumlu adlara göre muhtemel yinelenen kişileri gruplandıran, yalnızca analiz yapan **Benzer Kişileri Bul** özelliği eklendi.
- Kesin eşleşmelerin otomatik işlenmesini, belirsiz eşleşmelerin ise inceleme için ayrılmasını sağlayan dört yapılandırılabilir benzerlik düzeyi eklendi: **Tam**, **Güvenli**, **Normal** ve **Kapsamlı**.
- Doğrulanmış otomatik grupları; ana kaydı koruma, boş alanları doldurma veya tüm kayıtlardaki uyumlu değerleri birleştirme seçenekleriyle işleyen **Birleştirmeyi Uygula** özelliği eklendi.
- Önerilen işlemler için bir **Merge** raporu ve birleştirmede kaldırılan her satırı birleştirme bağlamıyla birlikte koruyan bir **MergeBackup** sayfası eklendi.
- Birleştirme analizi, yedekler ve günlükler; işlem günlüğü ve Verileri Temizle akışına dahil edildi.

## Özellikler

- VCF kişilerini mevcut kayıtların sonrasına, Data sayfasına aktarır.
- Aktarım veri yazmadan önce algılanan kodlamayı, kişi adlarını, atlanan alanları, telefon biçimi değişikliklerini ve eklenecek yeni sütunları önizletir.
- Yaygın vCard özelliklerini, katlanmış satırları, quoted-printable değerleri, UTF-8 ve ANSI kodlamalı dosyaları okur.
- Ayarlarda etkinleştirildiğinde, aktarım sırasında tanınan ve özel VCF alanları için Data sütunları ekler veya geri yükler.
- Tüm veri satırlarını ya da yalnızca seçili satırları vCard 3.0 veya CSV biçiminde dışa aktarır. Filtre nedeniyle gizlenen satırlar dışa aktarılmaz.
- vCard metnini doğru biçimde kaçışlayarak yazar; satırları vCard sınırında katlamayı ve dışa aktarılan UTF-8 dosyalarına BOM eklenip eklenmeyeceğini seçmenizi sağlar.
- Açıkça tanınabilen telefon numaralarını aktarımda, dışa aktarımda veya her iki aşamada isteğe bağlı olarak normalleştirir.
- Tam olarak aynı çalışma sayfası satırlarını veya ad sütunlarına göre yinelenen satırları kaldırır.
- Verileri değiştirmeden önce muhtemel yinelenen kişileri bulur; ardından kesin otomatik grupları birleştirirken belirsiz grupları inceleme için bırakır.
- Kişi birleştirmesiyle kaldırılan satırları **MergeBackup** sayfasına yedekler; isteğe bağlı olarak aktarım, dışa aktarım ve birleştirme ayrıntılarını **Log** sayfasına yazar.
- Çalışma kitabı arayüzünü yapılandırılmış dilde kullanmanızı sağlar.

## Gereksinimler

- VBA makroları etkinleştirilmiş masaüstü Microsoft Excel.
- Şu anda `Excel-VCF-Converter.xlsm` olarak dağıtılan, makro etkin çalışma kitabı.

`src/` içindeki `.bas` dosyaları okunabilir VBA kaynak modülleridir; bağımsız bir uygulama değildir.

## Başlangıç

1. `Excel-VCF-Converter.xlsm` dosyasını masaüstü Excel'de açın.
2. Makroları yalnızca çalışma kitabına güveniyorsanız etkinleştirin.
3. **Data** sayfasındaki düğmelerle kişileri içe veya dışa aktarın, benzer kişileri bulun, birleştirmeyi uygulayın, yinelenenleri kaldırın, verileri temizleyin ya da **Settings** sayfasını açın.

Kişi verileri, Data sayfasında başlık satırının altında başlar. Alan sütunları **Fields** sayfasında tanımlanır; bu nedenle tanınan kişi sütunları kodu sabit sütun numaralarına bağlamadan taşınabilir veya geri yüklenebilir.

## VCF dosyasını içe aktarma

1. **Import** seçeneğini belirleyin ve bir `.vcf` dosyası seçin.
2. Kodlamayı, kişi önizlemesini, uyarıları, telefon biçimlendirme sonuçlarını ve eklenecek ya da geri yüklenecek sütunları inceleyin.
3. Kişileri eklemek için onaylayın; Data sayfasını değiştirmeden iptal etmek için **Hayır** seçeneğini belirleyin.

İçe aktarıcı; yaygın kişi alanlarını, quoted-printable metni, katlanmış satırları ve otomatik UTF-8/ANSI algılamayı destekler. Fotoğraflar, logolar, sesler, anahtarlar ve diğer ikili alanlar içe aktarılmaz. Bir değer için kullanılabilir eşleşen sütun yoksa aktarıcı, ilgili alanı ya uygun bir sütun oluşturarak (etkinleştirildiyse) işler ya da bu alanın atlandığını bildirir.

## VCF dosyasını dışa aktarma

1. Kişileri, **Data** sayfasındaki başlıkların altında tutun.
2. **Export** seçeneğini belirleyin ve hedef dosyayı seçin.
3. Excel mevcut dosyanın değiştirilmesini sorarsa onaylayın.

Dışa aktarıcı, Ayarlar'daki **Dışa aktarma formatı** seçeneği üzerinden birden fazla çıktı formatını destekler: **vCard 3.0 (Standart)**, **Google Kişiler (CSV)**, **Google Kişiler (vCard 3.0)**, **Outlook (CSV)** ve **Apple / iCloud (vCard 3.0)**. Hem adı hem de kuruluşu olmayan satırlar atlanır. Dışa aktarma kapsamı tüm satırlar veya seçili satırlar olarak ayarlanabilir; etkin filtreler gizli satırları her zaman dışarıda bırakır.

## Yinelenen satırları kaldırma

Data sayfasındaki **Yinelenenleri Kaldır** düğmesini kullanın. Önce etkin filtreleri temizleyin. Ayarlar'daki **Yineleme ölçütü**, karşılaştırılacak sütunları belirler:

- **Tüm sütunlar** — tüm kişi sütunlarındaki değerleri aynı olan satırları kaldırır.
- **Ad sütunları** — yalnızca **Ad**, **2. ad** ve **Soyad** sütunlarını karşılaştırır; aynı ada sahip farklı kişiler yinelenen sayılabilir.

Onaydan sonra ilk eşleşen satır korunur, sonraki eşleşen satırlar kaldırılır. Bu işlem yedek oluşturmaz; önce çalışma kitabının bir kopyasını kaydedin. İşlem yinelenen satırları kaldırır, aynı kişi satırındaki yinelenen telefon veya e-posta değerlerini temizlemez.

## Verileri Temizle

**Verileri Temizle** onay ister; Data başlıklarının altındaki kişi satırlarını siler ve varsa **Log**, **Merge** ve **MergeBackup** sayfalarının içeriğini temizler. Data başlıkları ile **Ayarlar** ve **Fields** sayfaları korunur; yedek oluşturulmaz. Önce etkin filtreleri temizleyip çalışma kitabının bir kopyasını kaydedin.

## Benzer kişileri bulma ve birleştirme

**Benzerleri Bul**, Data sayfasını değiştirmeden analiz eder ve sonuçları **Merge** sayfasına yazar. Önce Data sayfasındaki tüm etkin filtreleri temizleyin.

Kişiler öncelikle ortak telefon numaraları veya e-posta adresleri ve uyumlu adlar üzerinden ilişkilendirilir. Tam olarak aynı satırlar da algılanır. Seçilen benzerlik düzeyi ad eşleştirmesini belirler:

- **Tam** — Ortak telefon numarası veya e-posta adresiyle birlikte aynı adlar.
- **Güvenli** — Ortak telefon numarası veya e-posta adresiyle birlikte aynı ya da birbirini içeren adlar.
- **Normal** — Güvenli eşleştirmeye ek olarak baş harfler ve tek karakterlik ad farklılıkları.
- **Kapsamlı** — Normal eşleştirmeye ek olarak sözcük sırasından bağımsız ad anahtarları ve daha geniş, korumalı bağlantılar.

Yaygın hizmet numaraları temkinli işlenir. Belirsiz eşleşmeler otomatik olarak birleştirilmek yerine inceleme için işaretlenir.

**Benzerleri birleştir**, planı yeniden hesaplar, onay ister, yalnızca otomatik grupları birleştirir ve tam yinelenen satırları kaldırır. İnceleme grupları birleştirilmez; işlem sonunda Data'da kalan tüm satırlardaki aynı aileye ait yinelenen telefon ve e-posta değerleri temizlenir. Birleştirilecek grup bulunmasa bile yinelenen değerler varsa, **Benzerleri birleştir** bunları temizlemeyi teklif eder. Satırları silmeden önce çalışma kitabı, özgün değerleri ve birleştirme bağlamını **MergeBackup** sayfasına yazar. Birleştirme yöntemi Settings sayfasından seçilir. İlk yuva korunur; farklı etiketlerdeki (ör. Cep ve İş) aynı değerler ayrı ayrı tutulur:

- **Yalnızca asıl kayıt** — Diğer kayıtlardaki bilgileri aktarmadan asıl kaydı tutar; gruptaki diğer satırlar kaldırılır.
- **Boşları doldur** — Asıl kaydın boş alanlarını diğer kayıtlardaki değerlerle doldurur; dolu alanları değiştirmez ve yeni sütun eklemez.
- **Hepsini birleştir** — mevcut uyumlu alanları kullanır ve izin verildiğinde sütun ekleyebilir

## Ayarlar

Çalışma kitabı seçeneklerini yapılandırmak için Data sayfasından **Ayarlar** sayfasını açın:

- **Dil ve içe aktarma** — **Dil**, **İçe aktarma kodlaması** (**Otomatik**, **UTF-8** veya **ANSI**), **ANSI kod sayfası**, **İçe aktarmada eksik sütunları ekle** ve **İçe aktarılan satırları renklendir** ayarları. Otomatik seçim geçerli UTF-8 dosyalarında UTF-8'i, diğerlerinde seçili ANSI kod sayfasını kullanır.
- **Ad ve telefonlar** — **Görünen ad biçimi**, **Tipsiz telefon numaraları**, **Telefon numaralarını biçimle** (**Kapalı**, içe aktarma, dışa aktarma veya ikisi), **Ülke kodu** ve **Ulusal önek** ayarları. Tanınmayan telefon numaraları değiştirilmez.
- **Dışa aktarma** — **Dışa aktarma formatı**, **Dışa aktarma kapsamı** (tüm satırlar veya seçili satırlar), **Dışa aktarmada UTF-8 BOM** ve **Dışa aktarmada uzun satırları katla** ayarları.
- **Günlük ve eşleştirme** — **Log sayfası oluştur** ayarı atlanan/geçersiz içe ve dışa aktarma öğelerinin günlüğe yazılmasını; **Yineleme ölçütü** yukarıdaki satır karşılaştırma kuralını; **Benzerlik düzeyi** ve **Birleştirme yöntemi** ise benzer kişi işlemlerini belirler.

Ayarlar, yerelleştirilmiş görünen etiketleri kullanır; VBA kodu bunları kararlı iç değerlere eşler. Bir ayar yoksa veya boşsa, çalışma kitabı tanımlanmış varsayılan değeri kullanır.

## Depo içeriği

- `Excel-VCF-Converter.xlsm` — makro etkin Excel çalışma kitabı.
- `src/mImport.bas` — VCF ayrıştırma, önizleme, alan ayırma ve içe aktarma.
- `src/mExport.bas` — vCard 3.0 ve CSV dışa aktarma (Standart, Google Kişiler, Outlook, Apple / iCloud).
- `src/mMerge.bas` — benzer kişi analizi ve Merge sayfası raporu.
- `src/mMergeApply.bas` — birleştirme hazırlığı, yedekleme, alanları birleştirme ve satır kaldırma.
- `src/mFields.bas` — alan tanımları ve Data sayfası sütun yönetimi.
- `src/mSettings.bas` — ayarlar, yerelleştirme ve çalışma kitabı başvuruları.
- `src/mCodec.bas` — vCard metni, kodlama, tarih, dosya ve telefon yardımcıları.
- `src/mTools.bas` — ilerleme göstergesi, günlük, yinelenenleri kaldırma ve veri temizleme.
- `docs/` — belge varlıkları.

## VBA kaynağını geliştirme

`src/` içindeki dosyalarda yapılan değişiklikler, `.xlsm` çalışma kitabına gömülü makroları otomatik olarak güncellemez. Değiştirilen VBA modülünü çalışma kitabının VBA projesine aktarın ve çalışma kitabını kaydederek eşitleyin. Modülleri değiştirmeden veya kişi verilerini düzenlemeden önce yedek alın.

## Gizlilik

Çalışma kitabını paylaşmadan önce varsa **Data**, **MergeBackup** ve **Log** sayfalarındaki kişisel kişi verilerini kaldırın.

## Lisans

Bu proje GPL-3.0 Lisansı ile lisanslanmıştır. Ayrıntılar için [LICENSE](LICENSE) dosyasına bakın.

## Yazar

Mesut Akcan  
[Blog](https://mesutakcan.blogspot.com) · [YouTube](https://www.youtube.com/mesutakcan)

Hata bildirimleri veya öneriler için bu depoda bir issue açın.
