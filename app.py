# music_store_streamlit.py
# Музыкальный магазин - Система учёта продаж на Streamlit

import streamlit as st
import pandas as pd
from datetime import datetime
from io import BytesIO


# ==================== БИЗНЕС-ЛОГИКА ====================

class Product:
    def __init__(self, pid, name, artist, genre, media, price, stock):
        self.id = pid
        self.name = name
        self.artist = artist
        self.genre = genre
        self.media = media
        self.price = price
        self.stock = stock


class MusicStore:
    def __init__(self):
        self.products = []
        self.sales = []
        self.orders = []
        self.total_revenue = 0.0
        self._init_demo_data()

    def _init_demo_data(self):
        self.products.append(Product(1, "Thriller", "Michael Jackson", "Pop", "CD", 15.99, 10))
        self.products.append(Product(2, "Back in Black", "AC/DC", "Rock", "Vinyl", 22.50, 5))
        self.products.append(Product(3, "Dark Side of the Moon", "Pink Floyd", "Rock", "DVD", 18.75, 0))
        self.products.append(Product(4, "Lemonade", "Beyoncé", "R&B", "CD", 14.99, 7))
        self.products.append(Product(5, "Abbey Road", "The Beatles", "Rock", "Vinyl", 25.00, 3))
        self.products.append(Product(6, "Nevermind", "Nirvana", "Grunge", "CD", 16.50, 8))
        self.products.append(Product(7, "The Eminem Show", "Eminem", "Hip-Hop", "CD", 13.99, 4))
        self.products.append(Product(8, "Rumours", "Fleetwood Mac", "Rock", "Vinyl", 27.99, 2))
        self.products.append(Product(9, "21", "Adele", "Pop", "DVD", 12.50, 6))
        self.products.append(Product(10, "Hotel California", "Eagles", "Rock", "CD", 19.99, 0))

    def find_product(self, pid):
        for p in self.products:
            if p.id == pid:
                return p
        return None

    def sell_product(self, pid, quantity, customer_name=""):
        product = self.find_product(pid)
        if not product:
            return {"success": False, "message": "❌ Товар не найден"}

        if product.stock < quantity:
            return {"success": False, "message": f"⚠️ Недостаточно товара. В наличии: {product.stock} шт."}

        total = product.price * quantity
        product.stock -= quantity
        self.total_revenue += total

        self.sales.append({
            "product_id": pid,
            "product_name": product.name,
            "artist": product.artist,
            "quantity": quantity,
            "total": total,
            "customer": customer_name or "Без имени",
            "date": datetime.now().strftime("%d.%m.%Y %H:%M")
        })

        return {"success": True, "message": f"✅ Продажа выполнена!", "total": total, "remaining_stock": product.stock}

    def create_order(self, pid, quantity, customer_name):
        product = self.find_product(pid)
        if not product:
            return {"success": False, "message": "❌ Товар не найден"}

        for order in self.orders:
            if order["product_id"] == pid and order["customer"] == customer_name and order[
                "status"] == "⏳ Ожидает поставки":
                order["quantity"] += quantity
                return {"success": True,
                        "message": f"📦 Заказ обновлён! Теперь {order['quantity']} шт. '{product.name}'"}

        self.orders.append({
            "product_id": pid,
            "product_name": product.name,
            "artist": product.artist,
            "quantity": quantity,
            "customer": customer_name,
            "status": "⏳ Ожидает поставки",
            "date": datetime.now().strftime("%d.%m.%Y %H:%M")
        })
        return {"success": True, "message": f"📦 Заказ на '{product.name}' оформлен!"}

    def complete_order(self, order_index):
        if 0 <= order_index < len(self.orders):
            order = self.orders[order_index]
            product = self.find_product(order["product_id"])
            if product:
                product.stock += order["quantity"]
                self.orders.pop(order_index)
                return {"success": True, "message": f"✅ Заказ на '{order['product_name']}' выполнен!"}
        return {"success": False, "message": "❌ Ошибка при выполнении заказа"}

    def get_stock_dataframe(self):
        data = []
        for p in self.products:
            status = "В наличии" if p.stock > 0 else "Нет в наличии"
            data.append({
                "ID": p.id,
                "Название": p.name,
                "Исполнитель": p.artist,
                "Жанр": p.genre,
                "Носитель": p.media,
                "Цена (руб)": p.price,
                "Остаток (шт)": p.stock,
                "Статус": status
            })
        return pd.DataFrame(data)

    def get_sales_dataframe(self):
        if not self.sales:
            return pd.DataFrame()
        return pd.DataFrame(self.sales)

    def get_orders_dataframe(self):
        if not self.orders:
            return pd.DataFrame()
        return pd.DataFrame(self.orders)

    def get_revenue(self):
        return self.total_revenue


# ==================== ЭКСПОРТ В EXCEL ====================

def export_to_excel(store):
    """Экспорт всех данных в Excel-файл с тремя листами"""
    output = BytesIO()

    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        # Лист 1: Склад
        stock_df = store.get_stock_dataframe()
        stock_df.to_excel(writer, sheet_name='Склад', index=False)

        # Лист 2: Заказы
        orders_df = store.get_orders_dataframe()
        if not orders_df.empty:
            orders_df.to_excel(writer, sheet_name='Заказы', index=False)
        else:
            pd.DataFrame({"Сообщение": ["Нет оформленных заказов"]}).to_excel(writer, sheet_name='Заказы', index=False)

        # Лист 3: Отчёт о продажах
        sales_df = store.get_sales_dataframe()

        # Создаём отчёт с заголовками
        workbook = writer.book
        sheet = workbook.create_sheet("Отчёт о продажах", 0)

        # Заголовки отчёта
        sheet['A1'] = "ОТЧЁТ О ПРОДАЖАХ МУЗЫКАЛЬНОГО МАГАЗИНА"
        sheet['A1'].font = openpyxl.styles.Font(bold=True, size=14)
        sheet.merge_cells('A1:F1')

        sheet['A2'] = f"Дата формирования: {datetime.now().strftime('%d.%m.%Y %H:%M')}"
        sheet.merge_cells('A2:F2')

        sheet['A3'] = f"Общая выручка: {store.get_revenue():.2f} руб."
        sheet['A3'].font = openpyxl.styles.Font(bold=True, size=12, color="27ae60")
        sheet.merge_cells('A3:F3')

        # Данные продаж
        if not sales_df.empty:
            for i, col in enumerate(['date', 'product_name', 'artist', 'quantity', 'total', 'customer'], 1):
                sheet.cell(row=5, column=i, value=col)
                sheet.cell(row=5, column=i).font = openpyxl.styles.Font(bold=True)

            for idx, row in sales_df.iterrows():
                sheet.cell(row=idx + 6, column=1, value=row.get('date', ''))
                sheet.cell(row=idx + 6, column=2, value=row.get('product_name', ''))
                sheet.cell(row=idx + 6, column=3, value=row.get('artist', ''))
                sheet.cell(row=idx + 6, column=4, value=row.get('quantity', ''))
                sheet.cell(row=idx + 6, column=5, value=row.get('total', ''))
                sheet.cell(row=idx + 6, column=6, value=row.get('customer', ''))
        else:
            sheet['A5'] = "Нет данных о продажах"
            sheet.merge_cells('A5:F5')

    return output.getvalue()


# ==================== ГЛАВНОЕ ПРИЛОЖЕНИЕ STREAMLIT ====================

def init_session_state():
    """Инициализация состояния сессии"""
    if 'store' not in st.session_state:
        st.session_state.store = MusicStore()
    if 'page' not in st.session_state:
        st.session_state.page = "Продажа"


def main():
    st.set_page_config(
        page_title="🎵 Музыкальный магазин",
        page_icon="🎵",
        layout="wide",
        initial_sidebar_state="expanded"
    )

    # CSS стили
    st.markdown("""
        <style>
        .stApp {
            background-color: #f0f0f0;
        }
        .main-header {
            background: linear-gradient(135deg, #667eea 0%, #764ba2 100%);
            padding: 1rem;
            border-radius: 10px;
            color: white;
            text-align: center;
            margin-bottom: 2rem;
        }
        .success-message {
            background-color: #d4edda;
            color: #155724;
            padding: 1rem;
            border-radius: 5px;
            border-left: 4px solid #28a745;
        }
        .warning-message {
            background-color: #fff3cd;
            color: #856404;
            padding: 1rem;
            border-radius: 5px;
            border-left: 4px solid #ffc107;
        }
        .info-box {
            background-color: #e3f2fd;
            padding: 1rem;
            border-radius: 5px;
            border-left: 4px solid #2196f3;
            margin: 1rem 0;
        }
        </style>
    """, unsafe_allow_html=True)

    init_session_state()
    store = st.session_state.store

    # Заголовок
    st.markdown("""
        <div class="main-header">
            <h1>🎵 Музыкальный магазин</h1>
            <p>Система учёта продаж</p>
        </div>
    """, unsafe_allow_html=True)

    # Боковая панель с навигацией
    with st.sidebar:
        st.image("https://cdn-icons-png.flaticon.com/512/167/167756.png", width=80)
        st.markdown("## 🎯 Навигация")

        page = st.radio(
            "Выберите раздел",
            ["🛒 Продажа", "📦 Склад", "📊 Отчёты", "📋 Заказы"],
            label_visibility="collapsed"
        )

        st.markdown("---")
        st.markdown("### 📊 Статистика")
        st.metric("💰 Общая выручка", f"{store.get_revenue():.2f} руб.")
        st.metric("📀 Всего товаров", len(store.products))
        st.metric("📦 Активных заказов", len(store.orders))

        st.markdown("---")
        st.caption("© 2024 Музыкальный магазин")

    # ==================== СТРАНИЦА ПРОДАЖИ ====================
    if page == "🛒 Продажа":
        st.markdown("## 🛒 Оформление продажи")

        col1, col2 = st.columns([1, 1])

        with col1:
            st.markdown("### 📋 Доступные товары")

            # Таблица товаров
            stock_df = store.get_stock_dataframe()

            # Форматирование для отображения
            display_df = stock_df.copy()
            display_df['Цена (руб)'] = display_df['Цена (руб)'].apply(lambda x: f"{x:.2f}")

            st.dataframe(
                display_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Статус": st.column_config.TextColumn(
                        "Статус",
                        help="Наличие товара на складе"
                    )
                }
            )

        with col2:
            st.markdown("### ✏️ Данные продажи")

            with st.form("sell_form", clear_on_submit=True):
                product_id = st.number_input("ID товара", min_value=1, max_value=100, step=1, key="sell_pid")

                # Показываем название товара при вводе ID
                product = store.find_product(product_id)
                if product:
                    st.info(f"📀 Выбран: **{product.name}** - {product.artist} (в наличии: {product.stock} шт.)")

                quantity = st.number_input("Количество", min_value=1, step=1, key="sell_qty")
                customer_name = st.text_input("Имя клиента", placeholder="Введите имя клиента", key="sell_customer")

                col_btn1, col_btn2 = st.columns(2)
                with col_btn1:
                    submitted = st.form_submit_button("✅ Продать", use_container_width=True, type="primary")
                with col_btn2:
                    order_submitted = st.form_submit_button("📦 Оформить заказ", use_container_width=True)

                if submitted:
                    if quantity > 0:
                        result = store.sell_product(product_id, quantity, customer_name)
                        if result["success"]:
                            st.success(
                                f"✅ {result['message']}\n\n💰 Сумма: {result['total']:.2f} руб.\n📦 Остаток: {result['remaining_stock']} шт.")
                            st.balloons()
                            st.rerun()
                        else:
                            st.error(result["message"])
                    else:
                        st.warning("Пожалуйста, укажите количество")

                if order_submitted:
                    if not customer_name:
                        st.warning("⚠️ Введите имя клиента для оформления заказа!")
                    elif quantity > 0:
                        result = store.create_order(product_id, quantity, customer_name)
                        if result["success"]:
                            st.success(result["message"])
                            st.rerun()
                        else:
                            st.error(result["message"])
                    else:
                        st.warning("Пожалуйста, укажите количество")

    # ==================== СТРАНИЦА СКЛАДА ====================
    elif page == "📦 Склад":
        st.markdown("## 📦 Управление складом")

        # Фильтры
        col_filter1, col_filter2, col_filter3 = st.columns(3)
        with col_filter1:
            genre_filter = st.selectbox("Фильтр по жанру", ["Все"] + list(set(p.genre for p in store.products)))
        with col_filter2:
            media_filter = st.selectbox("Фильтр по носителю", ["Все"] + list(set(p.media for p in store.products)))
        with col_filter3:
            stock_filter = st.selectbox("Фильтр по наличию", ["Все", "В наличии", "Нет в наличии"])

        # Применяем фильтры
        stock_df = store.get_stock_dataframe()

        if genre_filter != "Все":
            stock_df = stock_df[stock_df["Жанр"] == genre_filter]
        if media_filter != "Все":
            stock_df = stock_df[stock_df["Носитель"] == media_filter]
        if stock_filter != "Все":
            stock_df = stock_df[stock_df["Статус"] == stock_filter]

        # Отображение
        st.dataframe(
            stock_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                "Цена (руб)": st.column_config.NumberColumn("Цена (руб)", format="%.2f"),
                "Статус": st.column_config.TextColumn("Статус"),
                "Остаток (шт)": st.column_config.NumberColumn("Остаток (шт)", format="%d")
            }
        )

        # Статистика склада
        st.markdown("### 📊 Статистика склада")
        col_stat1, col_stat2, col_stat3, col_stat4 = st.columns(4)

        total_items = sum(p.stock for p in store.products)
        total_products = len(store.products)
        out_of_stock = sum(1 for p in store.products if p.stock == 0)
        avg_price = sum(p.price for p in store.products) / total_products if total_products > 0 else 0

        with col_stat1:
            st.metric("📦 Всего товаров на складе", total_items)
        with col_stat2:
            st.metric("🎵 Всего наименований", total_products)
        with col_stat3:
            st.metric("⚠️ Нет в наличии", out_of_stock)
        with col_stat4:
            st.metric("💰 Средняя цена", f"{avg_price:.2f} руб.")

        # Кнопка обновления
        if st.button("🔄 Обновить склад", use_container_width=True):
            st.rerun()

    # ==================== СТРАНИЦА ОТЧЁТОВ ====================
    elif page == "📊 Отчёты":
        st.markdown("## 📊 Отчёты и аналитика")

        # Выручка
        st.markdown("### 💰 Финансовый отчёт")
        revenue_col1, revenue_col2 = st.columns(2)
        with revenue_col1:
            st.metric("Общая выручка", f"{store.get_revenue():.2f} руб.", delta="с начала работы")
        with revenue_col2:
            sales_count = len(store.sales)
            st.metric("Количество продаж", f"{sales_count} шт.", delta="всего операций")

        # График продаж (если есть данные)
        if store.sales:
            st.markdown("### 📈 Динамика продаж")
            sales_df = store.get_sales_dataframe()
            if not sales_df.empty:
                # Группируем по дате
                sales_df['date_short'] = sales_df['date'].str[:10]
                daily_sales = sales_df.groupby('date_short')['total'].sum().reset_index()
                daily_sales.columns = ['Дата', 'Выручка']

                st.bar_chart(daily_sales.set_index('Дата'))

        # Таблица продаж
        st.markdown("### 📋 История продаж")
        sales_df = store.get_sales_dataframe()
        if not sales_df.empty:
            # Переименовываем колонки для отображения
            display_sales = sales_df[['date', 'product_name', 'artist', 'quantity', 'total', 'customer']].copy()
            display_sales.columns = ['Дата', 'Товар', 'Исполнитель', 'Кол-во', 'Сумма', 'Клиент']

            st.dataframe(
                display_sales,
                use_container_width=True,
                hide_index=True,
                column_config={
                    "Сумма": st.column_config.NumberColumn("Сумма", format="%.2f")
                }
            )
        else:
            st.info("ℹ️ Нет данных о продажах")

        # Экспорт
        st.markdown("### 💾 Экспорт данных")
        export_col1, export_col2 = st.columns([1, 2])
        with export_col1:
            if st.button("📎 Выгрузить все отчёты в Excel", use_container_width=True, type="primary"):
                try:
                    import openpyxl
                    excel_data = export_to_excel(store)
                    st.download_button(
                        label="📥 Скачать Excel-файл",
                        data=excel_data,
                        file_name=f"отчёт_муз_магазин_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        use_container_width=True
                    )
                except ImportError:
                    st.error("❌ Не установлена библиотека openpyxl!\n\nУстановите командой: pip install openpyxl")

    # ==================== СТРАНИЦА ЗАКАЗОВ ====================
    else:  # "📋 Заказы"
        st.markdown("## 📋 Управление заказами")

        orders_df = store.get_orders_dataframe()

        if not orders_df.empty:
            st.markdown("### 📦 Активные заказы")

            # Отображаем заказы
            display_orders = orders_df[['date', 'product_name', 'artist', 'quantity', 'customer', 'status']].copy()
            display_orders.columns = ['Дата', 'Товар', 'Исполнитель', 'Кол-во', 'Клиент', 'Статус']

            # Добавляем кнопки для выполнения заказов
            for idx, row in orders_df.iterrows():
                with st.container():
                    col1, col2, col3, col4, col5, col6, col7 = st.columns([2, 2, 2, 1, 2, 1.5, 1])
                    with col1:
                        st.write(row['date'])
                    with col2:
                        st.write(row['product_name'])
                    with col3:
                        st.write(row['artist'])
                    with col4:
                        st.write(row['quantity'])
                    with col5:
                        st.write(row['customer'])
                    with col6:
                        st.write(row['status'])
                    with col7:
                        if st.button("✅ Выполнить", key=f"complete_{idx}"):
                            result = store.complete_order(idx)
                            if result["success"]:
                                st.success(result["message"])
                                st.rerun()
                            else:
                                st.error(result["message"])
                    st.divider()
        else:
            st.info("ℹ️ Нет активных заказов")

        # Статистика заказов
        if store.orders:
            st.markdown("### 📊 Статистика заказов")
            col_stat1, col_stat2 = st.columns(2)
            with col_stat1:
                total_ordered = sum(o['quantity'] for o in store.orders)
                st.metric("Всего заказано товаров", total_ordered)
            with col_stat2:
                st.metric("Количество заказов", len(store.orders))


if __name__ == "__main__":
    try:
        import openpyxl
    except ImportError:
        pass  # Будет сообщено при попытке экспорта

    main()