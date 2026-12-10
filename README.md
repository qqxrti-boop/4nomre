# Məktəb KSQ Portalı (Next.js + Supabase + Vercel)

UTİS Excel bazası üzərindən işləyən, müəllimlərin bir-birindən təcrid olunduğu (RLS), Direktor və Müavin üçün ayrıca idarəetmə paneli olan elektron KSQ qiymətləndirmə sistemi.

## Qurulum Addımları

### 1. Supabase Bazasının Qurulması
1. [Supabase](https://supabase.com/) hesabınızda yeni layihə yaradın.
2. **SQL Editor** bölməsinə daxil olub `supabase/schema.sql` faylının içindəki kodu tam kopyalayıb **Run** düyməsini sıxın.
3. **Authentication → Providers → Email** bölməsində təsdiq e-poçtunu ("Confirm email") istəsəniz söndürə bilərsiniz ki, müəllimlər qeydiyyatdan keçən kimi dərhal daxil ola bilsinlər.
4. **Project Settings → API** bölməsindən `Project URL` və `anon public` açarını götürün.

### 2. Direktor / Müavin Hesabının Yaradılması
1. Saytda adi qaydada qeydiyyatdan keçin (ilk istifadəçi kimi).
2. Supabase panelində **Table Editor → profiles** cədvəlinə girib həmin istifadəçinin `role` sütununu `director` və ya `deputy` olaraq dəyişin.
3. Bundan sonra Direktor panelindən digər müavinləri də birbaşa sayt daxilindən təyin edə bilərsiniz.

### 3. GitHub və Vercel-də Yayımlama
1. Bu qovluqdakı bütün faylları GitHub-da yaratdığınız yeni repository-yə yükləyin.
2. [Vercel](https://vercel.com/) hesabınızda **Add New Project** seçib GitHub reponuzu bağlayın.
3. **Environment Variables** bölməsinə aşağıdakı 2 dəyişəni əlavə edin:
   - `NEXT_PUBLIC_SUPABASE_URL`
   - `NEXT_PUBLIC_SUPABASE_ANON_KEY`
4. **Deploy** düyməsini sıxın.
