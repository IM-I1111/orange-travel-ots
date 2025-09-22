import streamlit as st
import pandas as pd
from datetime import datetime, date
from urllib.parse import quote
from io import BytesIO
import matplotlib.pyplot as plt
from supabase import create_client, Client

# -----------------------------
# Column name mapping (Excel-style)
# -----------------------------
COL = {
    'id': 'ID',
    'entry_date': 'DOC_DATE',
    'client': 'CLIENT',
    'guest': 'GUEST_NAME',
    'hotel': 'HOTEL',
    'checkin': 'CHECKIN',
    'checkout': 'CHECKOUT',
    'nights': 'NIGHTS',
    'rate': 'PER_NIGHT',
    'TOTAL_ROOM_COST': 'TOTAL_ROOM_COST',
    'EXTRAS': 'EXTRAS',
    'final_amount': 'FINAL_AMOUNT',
    'employee': 'EMPLOYEE',
    'booking_type': 'DIRECT/MMT',
    'whatsapp_shared': 'whatsapp_shared',
    'gstin': 'GSTIN'
}

# -----------------------------
# Supabase Setup
# -----------------------------
SUPABASE_URL = st.secrets.get("SUPABASE_URL", "")
SUPABASE_KEY = st.secrets.get("SUPABASE_KEY", "")
supabase: Client = create_client(SUPABASE_URL, SUPABASE_KEY)

# -----------------------------
# Database functions (use exact Excel-style column names)
# -----------------------------
def add_booking(data: dict):
    supabase.table("bookings").insert(data).execute()

def get_booking_by_id(bid: int):
    res = supabase.table("bookings").select("*").eq(COL['id'], bid).execute()
    return res.data[0] if res.data else None

def update_booking(bid: int, data: dict):
    supabase.table("bookings").update(data).eq(COL['id'], bid).execute()

def delete_booking(bid: int):
    supabase.table("bookings").delete().eq(COL['id'], bid).execute()

def get_last_bookings(limit: int = 10):
    res = supabase.table("bookings").select("*").order(COL['id'], desc=True).limit(limit).execute()
    return pd.DataFrame(res.data)

def get_bookings_by_date(target_date: str):
    res = supabase.table("bookings").select("*").eq(COL['entry_date'], target_date).execute()
    return pd.DataFrame(res.data)

def get_bookings_by_month(year: int, month: int):
    prefix = f"{year}-{month:02d}"
    res = supabase.table("bookings").select("*").like(COL['entry_date'], f"{prefix}-%").execute()
    return pd.DataFrame(res.data)

# -----------------------------
# Helpers
# -----------------------------
def slip_text(r: dict):
    lines = []
    lines.append(f"BOOKING ID: {r.get(COL['id'])}")
    lines.append(f"**HOTEL NAME:** {r.get(COL['hotel'],'')}")
    lines.append(f"**CLIENT NAME:** {r.get(COL['client'],'')}")
    # guest column might have trailing space; mapping handles it
    lines.append(f"**GUEST NAME:** {r.get(COL['guest'],'')}")
    if r.get(COL['check_in']):
        lines.append(f"**CHECK IN:** {r.get(COL['check_in'])}" )
    if r.get(COL['check_out']):
        lines.append(f"**CHECK OUT:** {r.get(COL['check_out'])}" )
    lines.append(f"**NIGHTS:** {r.get(COL['nights'],'')}" )
    lines.append(f"**PER NIGHT COST:** ₹{r.get(COL['rate'],'')}" )
    lines.append(f"**ROOM COST:** *₹{r.get(COL['room_cost'],'')}*" )
    lines.append(f"**ADDITIONAL CHARGES:** *₹{r.get(COL['additional'],'')}*" )
    lines.append(f"**TOTAL AMOUNT:** *₹{r.get(COL['final_amount'],'')}*" )
    lines.append(f"**GSTIN:** {r.get(COL['gstin'],'-')}" )
    return "\n".join(lines)

def whatsapp_share_link(text: str):
    return f"https://wa.me/?text={quote(text)}"

def df_to_excel_bytes(df):
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, index=False)
    return output.getvalue()

def slip_to_image(r: dict):
    df = pd.DataFrame({
        'Field': ['Hotel','Client','Guest','Check-in','Check-out','Nights','Rate','Room Cost','Additional','Final Amount','GSTIN'],
        'Value': [r.get(COL['hotel'],''), r.get(COL['client'],''), r.get(COL['guest'],''),
                  r.get(COL['check_in'],''), r.get(COL['check_out'],''),
                  r.get(COL['nights'],''), r.get(COL['rate'],''), r.get(COL['room_cost'],''),
                  r.get(COL['additional'],''), r.get(COL['final_amount'],''), r.get(COL['gstin'],'')]
    })
    fig, ax = plt.subplots(figsize=(4, 0.4 * len(df)))
    ax.axis('off')
    table = ax.table(cellText=df.values, colLabels=df.columns, loc='center')
    table.auto_set_font_size(False)
    table.set_fontsize(9)
    table.scale(1, 1.1)
    buf = BytesIO()
    plt.savefig(buf, format='png', bbox_inches='tight')
    plt.close(fig)
    buf.seek(0)
    return buf

def show_share_buttons(record):
    col1, col2 = st.columns(2)
    with col1:
        st.download_button('📋 Copy Slip', slip_text(record), file_name=f"booking_{record.get(COL['id'])}.txt")
    with col2:
        st.markdown(
            f'<a href="{whatsapp_share_link(slip_text(record))}" target="_blank">'
            f'<button style="padding:10px 12px;background-color:#25D366;color:white;border-radius:8px;border:none;">📲 WhatsApp</button></a>',
            unsafe_allow_html=True
        )

# -----------------------------
# UI
# -----------------------------
st.set_page_config(page_title='Booking Ledger', layout='wide')
with st.sidebar:
    try:
        st.image('OTS LOGO Whit.jpg', use_container_width=True)
    except:
        st.markdown('**Orange Travel Solutions**')
    st.markdown("<h3 style='text-align: center; color: orange;'>Orange Travel Solutions</h3>", unsafe_allow_html=True)
    st.markdown('---')
    menu = ['Dashboard','Add Booking','Daily Report','Monthly Report']
    choice = st.radio('📌 Menu', menu)

# -----------------------------
# Dashboard
# -----------------------------
if choice == 'Dashboard':
    st.subheader('📊 Booking Dashboard')
    tab1, tab2 = st.tabs(['🔎 Search by ID','🧑‍🤝‍🧑 Search by Name'])

    with tab1:
        search_id = st.number_input('Enter Booking ID', min_value=1, step=1)
        if st.button('Search by ID'):
            record = get_booking_by_id(search_id)
            if record:
                st.markdown(f"## 📌 Booking #{search_id}" )
                st.text(slip_text(record))
                show_share_buttons(record)
                col1, col2 = st.columns(2)
                with col1:
                    with st.expander('✏️ Modify Booking'):
                        with st.form('edit_form'):
                            client = st.text_input('Client Name', value=record.get(COL['client'],''))
                            guest = st.text_input('Guest Name', value=record.get(COL['guest'],''))
                            hotel = st.text_input('Hotel Name', value=record.get(COL['hotel'],''))
                            try:
                                check_in_val = datetime.strptime(record.get(COL['check_in']), '%Y-%m-%d').date()
                            except:
                                check_in_val = date.today()
                            try:
                                check_out_val = datetime.strptime(record.get(COL['check_out']), '%Y-%m-%d').date()
                            except:
                                check_out_val = date.today()
                            check_in = st.date_input('Check-in', value=check_in_val)
                            check_out = st.date_input('Check-out', value=check_out_val)
                            nights = st.number_input('Nights', min_value=1, value=int(record.get(COL['nights']) or 1))
                            rate = st.number_input('Rate', min_value=0.0, value=float(record.get(COL['rate']) or 0.0), step=50.0)
                            additional = st.number_input('Additional', min_value=0.0, value=float(record.get(COL['additional']) or 0.0), step=50.0)
                            employee = st.text_input('Employee', value=record.get(COL['employee'],''))
                            btype = st.selectbox('Booking Type', ['Normal','MMT'], index=0 if record.get(COL['booking_type']) in (None,'Normal','Direct') else 1)
                            gstin = st.text_input('GSTIN', value=record.get(COL['gstin'],''))
                            save = st.form_submit_button('💾 Save Changes')
                        if save:
                            room_cost = nights * rate
                            final_amount = room_cost + additional
                            data = {
                                COL['client']: client, COL['guest']: guest, COL['hotel']: hotel,
                                COL['check_in']: str(check_in), COL['check_out']: str(check_out),
                                COL['nights']: int(nights), COL['rate']: float(rate), COL['room_cost']: float(room_cost),
                                COL['additional']: float(additional), COL['final_amount']: float(final_amount),
                                COL['employee']: employee, COL['booking_type']: btype, COL['gstin']: gstin
                            }
                            update_booking(search_id, data)
                            st.success('✅ Booking updated successfully!')
                with col2:
                    if st.button('🗑️ Delete Booking'):
                        delete_booking(search_id)
                        st.success('🗑️ Booking deleted successfully!')

            else:
                st.error('❌ Booking ID not found.')

    with tab2:
        keyword = st.text_input('Enter Guest or Hotel Name')
        if st.button('Search by Name'):
            if keyword.strip():
                r1 = supabase.table('bookings').select('*').ilike(COL['guest'], f"%{keyword}%").execute().data
                r2 = supabase.table('bookings').select('*').ilike(COL['hotel'], f"%{keyword}%").execute().data
                data = r1 + r2
                if data:
                    df = pd.DataFrame(data).drop_duplicates()
                    st.dataframe(df[[c for c in df.columns if c in [COL['id'],COL['guest'],COL['hotel'],COL['check_in'],COL['check_out'],COL['employee'],COL['final_amount']]]])
                    selected_id = st.selectbox('Select Booking ID to View', df[COL['id']].tolist())
                    if st.button('View Booking'):
                        record = get_booking_by_id(selected_id)
                        if record:
                            st.markdown(f"## 📌 Booking #{selected_id}" )
                            st.text(slip_text(record))
                            show_share_buttons(record)
                            col1, col2 = st.columns(2)
                            with col1:
                                with st.expander('✏️ Modify Booking'):
                                    with st.form('edit_form_name'):
                                        client = st.text_input('Client Name', value=record.get(COL['client'],''))
                                        guest = st.text_input('Guest Name', value=record.get(COL['guest'],''))
                                        hotel = st.text_input('Hotel Name', value=record.get(COL['hotel'],''))
                                        try:
                                            check_in_val = datetime.strptime(record.get(COL['check_in']), '%Y-%m-%d').date()
                                        except:
                                            check_in_val = date.today()
                                        try:
                                            check_out_val = datetime.strptime(record.get(COL['check_out']), '%Y-%m-%d').date()
                                        except:
                                            check_out_val = date.today()
                                        check_in = st.date_input('Check-in', value=check_in_val)
                                        check_out = st.date_input('Check-out', value=check_out_val)
                                        nights = st.number_input('Nights', min_value=1, value=int(record.get(COL['nights']) or 1))
                                        rate = st.number_input('Rate', min_value=0.0, value=float(record.get(COL['rate']) or 0.0), step=50.0)
                                        additional = st.number_input('Additional', min_value=0.0, value=float(record.get(COL['additional']) or 0.0), step=50.0)
                                        employee = st.text_input('Employee', value=record.get(COL['employee'],''))
                                        btype = st.selectbox('Booking Type', ['Normal','MMT'], index=0 if record.get(COL['booking_type']) in (None,'Normal','Direct') else 1)
                                        gstin = st.text_input('GSTIN', value=record.get(COL['gstin'],''))
                                        save = st.form_submit_button('💾 Save Changes')
                                    if save:
                                        room_cost = nights * rate
                                        final_amount = room_cost + additional
                                        data = {
                                            COL['client']: client, COL['guest']: guest, COL['hotel']: hotel,
                                            COL['check_in']: str(check_in), COL['check_out']: str(check_out),
                                            COL['nights']: int(nights), COL['rate']: float(rate), COL['room_cost']: float(room_cost),
                                            COL['additional']: float(additional), COL['final_amount']: float(final_amount),
                                            COL['employee']: employee, COL['booking_type']: btype, COL['gstin']: gstin
                                        }
                                        update_booking(selected_id, data)
                                        st.success('✅ Booking updated successfully!')
                            with col2:
                                if st.button('🗑️ Delete Booking'):
                                    delete_booking(selected_id)
                                    st.success('🗑️ Booking deleted successfully!')

                else:
                    st.warning('⚠️ No matching bookings found.')
            else:
                st.info('Please enter a name to search.')

    st.markdown('---')
    st.subheader('📊 Last 10 Bookings')
    df = get_last_bookings()
    if not df.empty:
        # drop booking_type and whatsapp_shared if present
        drop_cols = [c for c in [COL['booking_type'], COL['whatsapp_shared']] if c in df.columns]
        st.dataframe(df.drop(columns=drop_cols))
    else:
        st.info('No bookings yet.')

# -----------------------------
# Add Booking
# -----------------------------
elif choice == 'Add Booking':
    st.subheader('➕ Add New Booking')
    with st.form('add_form', clear_on_submit=True):
        CLIENT = st.text_input('CLIENT')
        GUEST_NAME = st.text_input('GUEST_NAME')
        HOTEL = st.text_input('HOTEL')
        CHECKIN = st.date_input('CHECKIN', value=date.today())
        CHECKOUT = st.date_input('CHECKOUT', value=date.today())
        NIGHTS = st.number_input('NIGHTS', min_value=1, value=1)
        PER_NIGHT = st.number_input('PER_NIGHT', min_value=0.0, step=50.0)
        EXTRAS = st.number_input('EXTRAS', min_value=0.0, step=50.0)
        EMPLOYEE = st.text_input('EMPLOYEE')
        DIRECT_MMT = st.selectbox('DIRECT/MMT', ['DIRECT','MMT'])
        GSTIN = st.text_input('GSTIN')

        TOTAL_ROOM_COST = NIGHTS * PER_NIGHT
        FINAL_AMOUNT = TOTAL_ROOM_COST + EXTRAS

        st.info(f"💰 Calculated Final Amount: ₹{FINAL_AMOUNT}")
        submit = st.form_submit_button('💾 Save Booking')

    if submit:
        DOC_DATE = date.today().strftime('%Y-%m-%d')
        data = {
            "DOC_DATE": DOC_DATE,
            "CLIENT": CLIENT,
            "GUEST_NAME": GUEST_NAME,
            "HOTEL": HOTEL,
            "CHECKIN": str(CHECKIN),
            "CHECKOUT": str(CHECKOUT),
            "NIGHTS": int(NIGHTS),
            "PER_NIGHT": float(PER_NIGHT),
            "TOTAL_ROOM_COST": float(TOTAL_ROOM_COST),
            "EXTRAS": float(EXTRAS),
            "FINAL_AMOUNT": float(FINAL_AMOUNT),
            "EMPLOYEE": EMPLOYEE,
            "DIRECT/MMT": DIRECT_MMT,
            "whatsapp_shared": "0",
            "GSTIN": GSTIN
        }
        add_booking(data)
        st.success('✅ Booking added successfully!')


# -----------------------------
# Daily Report
# -----------------------------
elif choice == 'Daily Report':
    st.subheader('📅 Daily Report')
    selected_date = st.date_input('Select Date', value=date.today())
    target = selected_date.strftime('%Y-%m-%d')
    df = get_bookings_by_date(target)
    if not df.empty:
        st.dataframe(df)
        # compute total using Excel-style column name
        total = df[COL['final_amount']].sum() if COL['final_amount'] in df.columns else 0
        st.success(f"💰 Total Amount: ₹{total}")
        df_total = df.copy()
        total_row = {col: '' for col in df_total.columns}
        total_row[COL['final_amount']] = total
        # find guest column key for total label
        guest_col = COL['guest']
        total_row[guest_col] = 'TOTAL'
        df_total = pd.concat([df_total, pd.DataFrame([total_row])], ignore_index=True)
        st.download_button('⬇️ Download Excel', df_to_excel_bytes(df_total), file_name=f'daily_{target}.xlsx')
    else:
        st.info('No bookings for this date.')

# -----------------------------
# Monthly Report
# -----------------------------
elif choice == 'Monthly Report':
    st.subheader('🗓️ Monthly Report')
    year = st.number_input('Year', min_value=2000, max_value=2100, value=date.today().year)
    month = st.number_input('Month', min_value=1, max_value=12, value=date.today().month)
    df = get_bookings_by_month(year, month)
    if not df.empty:
        st.dataframe(df)
        total = df[COL['final_amount']].sum() if COL['final_amount'] in df.columns else 0
        st.success(f"💰 Total Amount: ₹{total}")
        df_total = df.copy()
        total_row = {col: '' for col in df_total.columns}
        total_row[COL['final_amount']] = total
        total_row[COL['guest']] = 'TOTAL'
        df_total = pd.concat([df_total, pd.DataFrame([total_row])], ignore_index=True)
        st.download_button('⬇️ Download Excel', df_to_excel_bytes(df_total), file_name=f'monthly_{year}_{month:02d}.xlsx')
    else:
        st.info('No bookings for this month.')

# Footer
st.markdown("<hr><p style='text-align: center; color: gray;'>© Orange Travel Solutions – All Rights Reserved</p>", unsafe_allow_html=True)
