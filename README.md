# شارع المهارات

دليل مهارات لجروب: كل عضو له محل فيه مهاراته وخبراته وشغله، ومعاه ترشيح الأنسب لأي وصف شغلانة.

الصفحة: https://skills-street-beta.vercel.app/

## التشغيل

1. اعمل Google Sheet جديد، وافتح Extensions ثم Apps Script.
2. الصق محتوى `google-script/Code.gs` مكان الكود الموجود.
3. Deploy ثم New deployment ثم Web app. Execute as: Me، وWho has access: Anyone.
4. انسخ اللينك اللي بينتهي بـ `/exec` وحطه في `config.js`.

بيانات الأعضاء بتتحفظ في الشيت، مش في الـ repo.

فتح محل جديد محتاج دخول بحساب جوجل، وكل حساب له محل واحد. رقم تطبيق جوجل لازم يكون نفسه في `config.js` وفي `Code.gs`.
