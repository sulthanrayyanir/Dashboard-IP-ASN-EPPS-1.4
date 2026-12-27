"""The EPPS page lives under the existing Streamlit sidebar radio."""
from collections import Counter
from datetime import datetime,date
import hashlib
import sqlite3

import streamlit as st
from openpyxl.utils import get_column_letter
from . import history as store
from .reader import open_data, header, parse, clean
from .scoring import calculate, export, SEX, MODES

MIME='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
S=st.session_state


def shortdate(r):
    return datetime.fromisoformat(r['stamp']).strftime('%d/%m/%Y %H:%M:%S')


def birthday(r):
    return date.fromisoformat(r['birth']).strftime('%d/%m/%Y') if r['birth'] else '—'


def listing(r,preview=False):
    out={'Nama Lengkap':r['name'],'Waktu tes':shortdate(r),'Jenis Kelamin':SEX.get(r['sex'],'—'),
         'Tanggal Lahir':birthday(r),'Pendidikan Terakhir':r['education'] or '—',
         'Jawaban':f"{sum(v in (1,2) for v in r['answers'])}/225"}
    if preview:
        return {'Baris':r['line'],**out}
    return {'Nama Lengkap':out.pop('Nama Lengkap'),'Status':store.status(r),**out}


def reset_import():
    for k in ('ep_book','ep_rows','ep_parsed'):
        S.pop(k,None)
    S.ep_revision=S.get('ep_revision',0)+1


def import_panel(mode):
    rev=S.get('ep_revision',0)
    f=st.file_uploader('Excel respons Google Forms',type=['xlsx','xls'],key=f'ep_file_{rev}',
                       help='Pilih satu berkas .xlsx atau .xls. Berkas asli tidak diubah.')
    if f is None:
        for k in ('ep_book','ep_rows','ep_parsed'):
            S.pop(k,None)
        st.caption('Gunakan lembar berisi Timestamp, Nama Lengkap, dan Soal 1–225. Format lama juga diterima.')
        return
    content=f.getvalue()
    token=hashlib.sha256(content).hexdigest()[:20]
    try:
        if S.get('ep_book',(None,))[0]!=token:
            S.ep_book=(token,open_data(content,f.name))
        sheets=S.ep_book[1]
        if not sheets:
            st.warning('Tidak ada lembar data dalam berkas.')
            return
        sheet=st.selectbox('Lembar respons',sheets,key='ep_sheet_'+token)
        if S.get('ep_rows',(None,))[0]!=(token,sheet):
            rows,epoch=open_data(content,f.name,sheet)
            h,fields,questions=header(rows)
            S.ep_rows=((token,sheet),rows,epoch,h,fields,questions)
        _,rows,epoch,h,fields,questions=S.ep_rows
        choices={}
        for q,cols in sorted(questions.items()):
            if len(cols)==1:
                continue
            st.warning(f'Soal {q} muncul lebih dari sekali. Periksa sumber dan pilih kolom yang benar sebelum mengimpor.')
            for j in cols:
                st.caption(f'Kolom {get_column_letter(j)} · {clean(rows[h][j])}')
            choices[q]=st.selectbox(f'Kolom untuk Soal {q}',cols,format_func=get_column_letter,
                                  index=None,placeholder='Pilih kolom',key=f'ep_q_{token}_{sheet}_{q}')
        if None in choices.values():
            return
        fingerprint=(token,f.name,sheet,tuple(choices.items()))
        if S.get('ep_parsed',(None,))[0]!=fingerprint:
            S.ep_parsed=(fingerprint,*parse(rows,epoch,f.name,sheet,choices))
        _,records,issues=S.ep_parsed
    except ValueError as exc:
        st.error(str(exc))
        return
    except Exception as exc:
        st.error(f'Berkas tidak terbaca ({type(exc).__name__}). Simpan ulang sebagai .xlsx tanpa kata sandi dan pilih lembar respons.')
        return
    if not records and not issues:
        st.warning('Lembar ini tidak memuat respons.')
        return
    complete=sum(store.valid(r) for r in records)
    st.markdown(f"**{len(records)} respons** · {complete} lengkap · {len(records)-complete} belum lengkap · "
                f"{sum(not r['sex'] for r in records)} perlu pilihan jenis kelamin")
    if records:
        st.dataframe([listing(r,True) for r in records[:5]],hide_index=True)
    if issues:
        st.warning('Periksa baris berikut. Baris tanpa nama atau waktu yang sah tidak disimpan. Jawaban yang belum lengkap tetap ditampilkan.')
        st.dataframe(issues,hide_index=True,height=min(175,38+35*len(issues)))
    if records:
        st.caption('Klik Impor data untuk membuka pilihan peserta dan jenis kelamin. Pilihan berlaku per peserta.')
    if records and st.button('Impor data',icon=':material/upload:',type='primary',key='ep_import'):
        added=store.ingest(records,mode)
        S.ep_flash=f'{added} respons ditambahkan. {len(records)-added} salinan identik dilewati.'
        for k in ('ep_search','ep_filter','ep_selected','ep_picker'):
            S.pop(k,None)
        reset_import()
        st.rerun()


def warn_answers(r):
    missing=[str(i) for i,a in enumerate(r['answers'],1) if a==0]
    invalid=[str(i) for i,a in enumerate(r['answers'],1) if a==-1]
    message=[f"Tes terbaru belum lengkap. {225-len(missing)-len(invalid)} dari 225 jawaban sah."]
    if missing:
        message.append('Soal '+', '.join(missing)+' belum dijawab.')
    if invalid:
        message.append('Soal '+', '.join(invalid)+' harus bernilai 1 atau 2.')
    st.warning(' '.join(message))
    st.caption('Perbaiki baris sumber dan impor ulang. Periksa versi jawaban bila terjadi konflik.')


def detail(r,mode):
    token=r['id']
    st.text(f"{r['name']}  ·  {shortdate(r)}")
    st.caption(f"Tanggal lahir {birthday(r)}  ·  Pendidikan {r['education'] or '—'}  ·  {r['sheet']}  ·  Baris {r['line']}")
    if r.get('conflict'):
        versions=r['conflict']
        st.warning('Ada jawaban berbeda dengan waktu tes yang sama. Pilih satu versi setelah memeriksa berkas sumber.')
        variants=[i for i in range(225) if len({v['answers'][i] for v in versions})>1]
        st.dataframe([{'Soal':n+1,**{f'Versi {i+1}':str(v['answers'][n]) if v['answers'][n]>0 else '—' for i,v in enumerate(versions)}} for n in variants],hide_index=True)
        labels={v['id']:f"Versi {i+1} · {v['source']} · {v['sheet']} · baris {v['line']} · {sum(x>0 for x in v['answers'])}/225" for i,v in enumerate(versions)}
        pick=st.selectbox('Versi jawaban',list(labels),format_func=labels.get,index=None,placeholder='Pilih versi',key='ep_version_'+token)
        if st.button('Gunakan versi terpilih',disabled=not pick):
            store.resolve(r,pick)
            S.ep_selected=pick
            S.ep_reveal=True
            st.rerun()
        return
    original=r.get('form_sex','' if r['manual'] else r['sex'])
    if original and r['sex']!=original:
        st.caption(f"Data formulir: {SEX[original]}. Perubahan ini hanya tersimpan di dashboard EPPS.")
    if not store.valid(r):
        warn_answers(r)
    if not r['sex']:
        st.info('Pilih Laki-laki atau Perempuan di atas. Jika 225 jawaban lengkap, skor dan tombol Ekspor Excel akan langsung muncul.')
    if not store.valid(r) or not r['sex']:
        return
    score=calculate(r['answers'],r['sex'],mode)
    st.divider()
    left,right=st.columns([2,1])
    left.markdown('**Hasil skoring**')
    left.caption(f"{MODES[mode]} · Norma {SEX[r['sex']]} · Konsistensi (con) {score['con']}/15")
    filename,content=export(r,mode)
    right.download_button('Ekspor Excel',content,file_name=filename,mime=MIME,type='primary',
                          icon=':material/download:',width='stretch',on_click='ignore',key=f"ep_x_{token}_{mode}_{r['sex']}")
    st.dataframe([{**v,'Inter':str(v['Inter']),'Intra':str(v['Intra'])} for v in score['scales']],
                 hide_index=True,height=566,column_config={'Skala':st.column_config.TextColumn('Skala'),
                 'Sum':st.column_config.ProgressColumn('Sum',format='%d',min_value=0,max_value=28)})
    st.caption('Satu berkas Excel untuk peserta ini dengan tampilan lembar Poltek.')


def summary(records):
    counts=Counter(store.status(r) for r in records)
    for box,label,n in zip(st.columns(4),('Tes ditampilkan','Siap ekspor','Pilih jenis kelamin','Perlu diperiksa'),
                          (len(records),counts['Siap ekspor'],counts['Pilih jenis kelamin'],counts['Belum lengkap']+counts['Konflik jawaban'])):
        box.metric(label,n,border=True)


def remember_participant():
    S.ep_selected = S.ep_picker


def choose_sex(token, mode):
    # Widget callbacks run before the new list, metrics and download are built.
    value = S['ep_sex_' + token]
    if value not in SEX:
        return
    store.change_sex(token, value, mode)
    S.ep_selected = token
    if S.get('ep_filter') in ('Pilih jenis kelamin', 'Siap ekspor'):
        S.ep_filter = 'Semua status'


def browse(records, mode):
    st.subheader('Skoring per peserta')
    if S.pop('ep_reveal', False):
        S.ep_filter = 'Semua status'
        S.ep_search = ''
    a,b=st.columns([2,1])
    query=a.text_input('Cari nama',key='ep_search',placeholder='Ketik nama peserta',icon=':material/search:').strip().casefold()
    status=b.selectbox('Status tes',['Semua status','Siap ekspor','Pilih jenis kelamin','Belum lengkap','Konflik jawaban'],key='ep_filter')
    shown=[r for r in records if query in r['name'].casefold() and (status=='Semua status' or store.status(r)==status)]
    if not shown:
        st.info('Tidak ada peserta yang cocok. Ubah pencarian atau status tes.')
        return

    by_id = {r['id']: r for r in shown}
    ids = list(by_id)
    # Select the first visible row on initial load. Do not assume its sex.
    previous = S.get('ep_selected')
    selected = previous if previous in by_id else ids[0]
    if previous and not any(r['id']==previous for r in records):
        st.warning('Daftar tes terbaru berubah. Periksa kembali nama dan waktu tes yang dipilih.')
    S.ep_selected = selected
    if S.get('ep_picker') != selected:
        S.ep_picker = selected

    def label(token):
        r = by_id[token]
        return f"{r['name']} · {shortdate(r)} · {r['sheet']} · baris {r['line']}"

    with st.container(border=True):
        left, right = st.columns([2, 1])
        token = left.selectbox('Pilih peserta', ids, format_func=label, key='ep_picker',
                               on_change=remember_participant, index=None, placeholder='Pilih peserta')
        if token in by_id:
            r = by_id[token]
            right.radio('Jenis kelamin', list(SEX), format_func=SEX.get, horizontal=True,
                        index=list(SEX).index(r['sex']) if r['sex'] in SEX else None,
                        key='ep_sex_'+token, on_change=choose_sex, args=(token,mode),
                        help='Pilihan tersimpan untuk tes ini saja. Hasil dan Excel mengikuti pilihan yang aktif.')
            detail(r,mode)
        else:
            st.info('Pilih peserta untuk membuka hasil tes.')

    st.subheader('Daftar peserta')
    attention=[r for r in shown if not store.valid(r) or r.get('conflict')]
    if attention:
        st.warning(f"{len(attention)} tes perlu diperiksa. Pilih peserta untuk melihat jawaban yang belum lengkap atau konflik.")
    st.caption(f'{len(shown)} hasil · Pilih baris untuk menampilkan hasil peserta di atas.')
    table_key='ep_table_'+store.code([ids,token])[:16]
    def select():
        chosen=S[table_key]['selection']['rows']
        if chosen:
            S.ep_selected=ids[chosen[0]]
            S.ep_picker=S.ep_selected
    st.dataframe([listing(r) for r in shown],key=table_key,hide_index=True,height=min(315,39+35*len(shown)),
                 on_select=select,selection_mode='single-row')


def _page():
    st.title('🧮 Skoring Tes EPPS')
    st.caption('Versi 1.4 · Pilih peserta dan jenis kelamin untuk melihat skor dan mengunduh Excel.')
    prior=store.preference()
    mode=st.sidebar.radio('Acuan skoring EPPS',list(MODES),format_func=MODES.get,index=list(MODES).index(prior),key='ep_mode')
    if prior!=mode:
        store.preference(mode)
    if mode=='prpn':
        st.warning('Rumus PRPN asli aktif. Sebanyak 33 rujukan berbeda dari nomor tercetak. Rumus ini membaca 216 nomor unik. Semua 225 jawaban tetap wajib diisi.')
    else:
        st.sidebar.caption('Sesuai nomor pada lembar manual dan 19 lembar peserta. PRPN asli tersedia untuk pembandingan.')
    if S.get('ep_flash'):
        st.success(S.pop('ep_flash'))
    records=store.latest()
    if records:
        summary(records)
    with st.expander('Impor data Excel',expanded=not records,icon=':material/upload_file:',key='ep_import_box_'+str(S.get('ep_revision',0))):
        import_panel(mode)
    if not records:
        st.info('Belum ada data EPPS di perangkat ini. Unggah berkas, pilih lembar respons, lalu klik Impor data.')
    else:
        browse(records,mode)
    with st.expander('Penyimpanan dan acuan',icon=':material/info:'):
        st.write('Respons dan pilihan jenis kelamin disimpan di komputer yang menjalankan dashboard. Empat identitas yang cocok menampilkan tes terbaru. Data lama tanpa identitas lengkap ditampilkan terpisah.')
        st.code(str(store.location()),language=None)
        st.write('Acuan 225 mengikuti nomor tercetak. Acuan PRPN mereproduksi rumus lembar PRPN, termasuk rujukan berulang. Perubahan acuan memperbarui tampilan dan unduhan berikutnya tanpa mengubah berkas yang sudah diunduh.')
        if records:
            confirm=st.checkbox('Saya ingin menghapus seluruh riwayat EPPS lokal, termasuk pilihan jenis kelamin.',key='ep_confirm')
            if st.button('Hapus riwayat EPPS',disabled=not confirm,key='ep_remove'):
                store.remove_all()
                reset_import()
                S.pop('ep_selected',None)
                st.rerun()


def show():
    try:
        _page()
    except (sqlite3.Error,OSError) as exc:
        st.error('Penyimpanan atau templat EPPS tidak tersedia. Periksa izin folder dan pastikan ZIP telah diekstrak seluruhnya.')
        st.caption(str(exc))
