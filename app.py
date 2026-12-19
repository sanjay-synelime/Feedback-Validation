import streamlit as st
import pandas as pd
from io import BytesIO
from validator import validate
st.set_page_config(page_title='Feedback Validator',page_icon='✅',layout='wide')
st.title('Feedback Validation Tool')
st.caption('Retain verification and additional changes • Local Excel comparison')
a,b=st.columns(2)
f=a.file_uploader('1. Feedback file',type=['xlsx']); c=b.file_uploader('2. Changes file',type=['xlsx'])
if f and c:
    try:
        df=pd.DataFrame(validate(f,c))
        if df.empty: st.info('No validation requests found.'); st.stop()
        s=df.Status; skip=s.eq('SKIPPED'); match=s.eq('MATCH'); review=~(skip|match|s.eq('MISMATCH'))
        for col,(label,n) in zip(st.columns(5), [('Checks',int((~skip).sum())),('Matched',int(match.sum())),('Mismatch',int(s.eq('MISMATCH').sum())),('Needs review',int(review.sum())),('Skipped',int(skip.sum()))]): col.metric(label,n)
        for tab,sheet in zip(st.tabs(['All results','Retain','Additional changes']),[None,'CHANGED_ITEMS','ADDITIONAL CHANGES']):
            with tab:
                view=df if sheet is None else df[df.Sheet==sheet]
                options=sorted(view.Status.unique()); selected=st.multiselect('Filter status',options,default=options,key=str(sheet))
                st.dataframe(view[view.Status.isin(selected)],hide_index=True,use_container_width=True)
        out=BytesIO()
        with pd.ExcelWriter(out,engine='xlsxwriter',engine_kwargs={'options':{'strings_to_formulas':False,'strings_to_urls':False}}) as writer:
            df.to_excel(writer,sheet_name='All Results',index=False)
            for sheet in ['CHANGED_ITEMS','ADDITIONAL CHANGES']: df[df.Sheet==sheet].to_excel(writer,sheet_name=sheet,index=False)
            for ws in writer.sheets.values(): ws.freeze_panes(1,0); ws.set_column(0,8,24)
        st.download_button('Download validation report',out.getvalue(),'validation_report.xlsx')
    except Exception as e: st.error(f'Validation could not complete: {e}')
else: st.info('Upload both workbooks to start validation.')
