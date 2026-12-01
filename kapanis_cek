name: Iddaa Kapanis Oranlari

on:
  schedule:
    # Her 15 dakikada bir (:02, :17, :32, :47 — GitHub yoğunluğunu atlar)
    # Public repoda sınırsız/ücretsizdir. Yaklaşan maç yoksa 5 sn'de kapanır;
    # maç varsa başlayana kadar bekleyip T-55sn ve T-20sn tam kapanışı yakalar.
    - cron: '2,17,32,47 * * * *'
  workflow_dispatch:
    inputs:
      pencere_dk:
        description: 'Önümüzdeki kaç dakikalık maçlar çekilsin? (Hızlı test için 720 yaz)'
        required: false
        default: '18'
      sniper_aktif:
        description: 'Son 55sn/20sn bekleme modu (1=Açık, 0=Hemen çekip bitir)'
        required: false
        default: '0'

permissions:
  contents: write

concurrency:
  group: iddaa-kapanis-sync
  cancel-in-progress: false

jobs:
  yakala:
    runs-on: ubuntu-latest
    timeout-minutes: 25
    steps:
      - name: Depoyu çek
        uses: actions/checkout@v4

      - name: Python kur
        uses: actions/setup-python@v5
        with:
          python-version: '3.11'
          cache: 'pip'

      - name: Paketleri yükle
        run: pip install -q -r requirements.txt

      - name: Tam kapanış oranlarını yakala ve biten maçları sonuçlandır
        env:
          PENCERE_DK: ${{ github.event.inputs.pencere_dk || '18' }}
          SNIPER_AKTIF: ${{ github.event.inputs.sniper_aktif || '1' }}
        run: python kapanis_yakala.py

      - name: Değişiklik varsa kaydet
        run: |
          if [ -n "$(git status --porcelain data/)" ]; then
            git config user.name "iddaa-kapanis-bot"
            git config user.email "bot@users.noreply.github.com"
            git add data/
            git commit -m "chore: kapanis & skor $(date -u +'%Y-%m-%d %H:%M UTC')"
            git pull --rebase origin main || true
            git push
          else
            echo "Yeni kapanış veya sonuç verisi yok, commit atlandı."
          fi
