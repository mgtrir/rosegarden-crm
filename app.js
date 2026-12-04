<!DOCTYPE html>
<html lang="ru">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Роуз Гарден — CRM и Склад</title>
    
    <!-- Предварительное подключение к серверам для максимального ускорения -->
    <link rel="preconnect" href="https://www.gstatic.com" crossorigin>
    <link rel="preconnect" href="https://rosegarden-db-default-rtdb.europe-west1.firebasedatabase.app" crossorigin>
    <link rel="preconnect" href="https://cdnjs.cloudflare.com" crossorigin>
    <link rel="preconnect" href="https://cdn.jsdelivr.net" crossorigin>

    <!-- Мобильная консоль Eruda (отложенная фоновая загрузка без блокировки рендеринга страницы) -->
    <script>
        window.addEventListener('DOMContentLoaded', () => {
            const erudaScript = document.createElement('script');
            erudaScript.src = 'https://cdn.jsdelivr.net/npm/eruda';
            erudaScript.onload = () => { if (window.eruda) eruda.init(); };
            document.body.appendChild(erudaScript);
        });
    </script>

    <!-- Firebase SDK (v9 Compat) -->
    <script src="https://www.gstatic.com/firebasejs/9.23.0/firebase-app-compat.js"></script>
    <script src="https://www.gstatic.com/firebasejs/9.23.0/firebase-auth-compat.js"></script>
    <script src="https://www.gstatic.com/firebasejs/9.23.0/firebase-database-compat.js"></script>
    <!-- SheetJS для импорта и экспорта Excel -->
    <script src="https://cdnjs.cloudflare.com/ajax/libs/xlsx/0.18.5/xlsx.full.min.js"></script>
    <!-- Chart.js для аналитики -->
    <script src="https://cdn.jsdelivr.net/npm/chart.js"></script>

    <style>
        :root {
            --primary: #d45d79;
            --primary-hover: #c0405d;
            --bg: #fcf8f8;
            --card-bg: #ffffff;
            --text: #2b2b2b;
            --text-muted: #666666;
            --accent: #2e7d32;
            --badge-bg: rgba(0, 0, 0, 0.7);
            --border: #eeeeee;
            --card-min-width: 260px;
            --image-height: 240px;
        }

        * { box-sizing: border-box; margin: 0; padding: 0; font-family: 'Segoe UI', system-ui, sans-serif; }
        body { background-color: var(--bg); color: var(--text); line-height: 1.5; padding-bottom: 100px; }

        header { background: var(--card-bg); padding: 1rem 1.5rem; box-shadow: 0 2px 10px rgba(0,0,0,0.05); position: sticky; top: 0; z-index: 100; border-bottom: 1px solid var(--border); }
        .header-container { max-width: 1200px; margin: 0 auto; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; }
        .logo { font-size: 1.4rem; font-weight: 700; color: var(--primary); text-decoration: none; display: flex; align-items: center; gap: 6px; }

        .cloud-status { display: flex; align-items: center; gap: 6px; font-size: 0.8rem; background: #e8f5e9; color: #2e7d32; padding: 4px 10px; border-radius: 20px; font-weight: 600; }
        .nav-actions { display: flex; gap: 8px; align-items: center; flex-wrap: wrap; }

        .hero { text-align: center; padding: 1.5rem 1rem 0.5rem; max-width: 800px; margin: 0 auto; }
        .hero h1 { font-size: 1.8rem; color: #222; margin-bottom: 0.3rem; }
        .hero p { color: var(--text-muted); font-size: 0.95rem; }

        .toolbar { max-width: 1200px; margin: 1rem auto; padding: 0 1rem; display: flex; flex-direction: column; gap: 10px; }
        .search-box { width: 100%; position: relative; }
        .search-box input { width: 100%; padding: 0.6rem 1rem; border: 1px solid #ccc; border-radius: 8px; font-size: 0.95rem; outline: none; }

        .filter-row { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
        .filter-label { font-size: 0.82rem; font-weight: 700; color: #555; white-space: nowrap; min-width: 110px; }

        .size-filter { display: flex; gap: 6px; overflow-x: auto; padding-bottom: 4px; flex: 1; align-items: center; }
        .size-chip { background: #eef2f5; border: 1px solid #dcdfe3; padding: 5px 12px; border-radius: 16px; font-size: 0.85rem; cursor: pointer; white-space: nowrap; font-weight: 500; transition: all 0.2s ease; }
        .size-chip.active { background: var(--primary); color: white; border-color: var(--primary); }

        .catalog { max-width: 1200px; margin: 1rem auto; padding: 0 1rem; display: grid; grid-template-columns: repeat(auto-fill, minmax(var(--card-min-width), 1fr)); gap: 1.5rem; transition: all 0.3s ease; }
        .card { background: var(--card-bg); border-radius: 12px; overflow: hidden; box-shadow: 0 4px 15px rgba(0,0,0,0.05); border: 1px solid var(--border); display: flex; flex-direction: column; position: relative; }

        .image-wrapper { position: relative; width: 100%; height: var(--image-height); background-color: #f0f0f0; overflow: hidden; transition: height 0.3s ease; }
        .image-wrapper img { width: 100%; height: 100%; object-fit: cover; }

        .size-tag { position: absolute; top: 10px; left: 10px; background: rgba(255,255,255,0.95); color: #333; font-weight: 700; padding: 3px 8px; border-radius: 6px; font-size: 0.8rem; box-shadow: 0 2px 5px rgba(0,0,0,0.15); }
        .category-tag { position: absolute; top: 10px; right: 10px; background: rgba(0,0,0,0.7); color: #fff; font-weight: 600; padding: 3px 8px; border-radius: 6px; font-size: 0.75rem; }

        .card-body { padding: 1rem; display: flex; flex-direction: column; flex-grow: 1; }
        .card-title { font-size: 1.1rem; font-weight: 600; margin-bottom: 0.3rem; line-height: 1.3; }

        .card-footer-action { margin-top: auto; padding-top: 0.8rem; display: flex; flex-direction: column; gap: 8px; border-top: 1px solid #f0f0f0; }
        .cart-input-box { display: flex; align-items: center; gap: 4px; width: 100%; }
        .cart-qty-input { width: 60px; padding: 6px; font-size: 0.95rem; font-weight: bold; text-align: center; border: 1px solid #ccc; border-radius: 6px; outline: none; }

        .btn { background-color: var(--primary); color: white; border: none; padding: 0.5rem 1rem; border-radius: 6px; cursor: pointer; font-weight: 600; font-size: 0.9rem; transition: background-color 0.2s ease; text-decoration: none; display: inline-flex; align-items: center; justify-content: center; gap: 6px; }
        .btn:hover { background-color: var(--primary-hover); }
        .btn-outline { background-color: transparent; border: 1px solid var(--primary); color: var(--primary); }
        .btn-outline:hover { background-color: #fdf0f3; }
        .btn-sm { padding: 0.38rem 0.6rem; font-size: 0.85rem; }
        .btn-dark { background-color: #333; color: white; }
        .btn-dark:hover { background-color: #111; }
        .btn-success { background-color: #2e7d32; color: white; }
        .btn-danger { background-color: #c62828; color: white; }

        .cart-bar { position: fixed; bottom: 0; left: 0; right: 0; background: #ffffff; border-top: 2px solid var(--primary); padding: 0.8rem 1.5rem; box-shadow: 0 -4px 20px rgba(0,0,0,0.15); z-index: 200; display: flex; justify-content: space-between; align-items: center; max-width: 1200px; margin: 0 auto; border-radius: 12px 12px 0 0; flex-wrap: wrap; gap: 10px; }

        .modal { display: none; position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: rgba(0,0,0,0.5); z-index: 1000; align-items: center; justify-content: center; padding: 1rem; }
        .modal.active { display: flex !important; }

        /* Документы, печатные формы и окна редактирования всегда открываются поверх списков заказов и клиентов */
        #printInvoiceModal,
        #printSt1InvoiceModal,
        #printWarehouseInvoiceModal,
        #printPackingModal,
        #saveOrderModal,
        #clientPricesModal,
        #clientSalesModal,
        #boxSettingsModal,
        #printProcurementModal {
            z-index: 1200 !important;
        }
        .modal-content { background: white; border-radius: 12px; width: 100%; max-width: 1100px; max-height: 90vh; overflow-y: auto; padding: 1.5rem; box-shadow: 0 10px 30px rgba(0,0,0,0.2); }
        .modal-header { display: flex; justify-content: space-between; align-items: center; border-bottom: 1px solid var(--border); padding-bottom: 1rem; margin-bottom: 1rem; }
        .close-btn { background: none; border: none; font-size: 1.5rem; cursor: pointer; color: #888; }

        .table-responsive { overflow-x: auto; }
        table { width: 100%; border-collapse: collapse; margin-top: 0.5rem; font-size: 0.88rem; }
        th, td { border: 1px solid #e5e5e5; padding: 8px 10px; text-align: left; vertical-align: middle; }
        th { background-color: #f8f9fa; font-weight: 600; }

        .form-group { margin-bottom: 1rem; }
        .form-group label { display: block; font-weight: 600; margin-bottom: 0.3rem; font-size: 0.85rem; }
        .form-control { width: 100%; padding: 0.5rem; border: 1px solid #ccc; border-radius: 6px; font-size: 0.9rem; }
        .form-row { display: grid; grid-template-columns: repeat(auto-fit, minmax(160px, 1fr)); gap: 10px; }

        .stock-direct-input { width: 75px; padding: 4px; font-size: 1rem; font-weight: bold; color: var(--primary); text-align: center; border: 1px solid #ccc; border-radius: 6px; outline: none; background: #fff; }
        .stock-action-box { display: flex; align-items: center; gap: 4px; flex-wrap: nowrap; }
        .stock-num-input { width: 60px; padding: 4px 6px; border: 1px solid #ccc; border-radius: 4px; font-weight: bold; text-align: center; }

        .fin-cards { display: grid; grid-template-columns: repeat(auto-fit, minmax(200px, 1fr)); gap: 1.5rem; margin-bottom: 1.5rem; }
        .fin-card { background: #f8fafc; border: 1px solid #e2e8f0; border-radius: 10px; padding: 1.2rem; text-align: center; }
        .fin-card h4 { font-size: 0.85rem; color: #64748b; margin-bottom: 0.4rem; text-transform: uppercase; }
        .fin-card .num { font-size: 1.5rem; font-weight: 800; color: #1e293b; }
        .fin-card.income .num { color: #2e7d32; }
        .fin-card.expense .num { color: #c62828; }
        .fin-card.profit .num { color: #0284c7; }

        .role-badge { padding: 3px 8px; border-radius: 12px; font-size: 0.75rem; font-weight: bold; }
        .role-admin { background: #fef3c7; color: #92400e; }
        .role-manager { background: #e0f2fe; color: #0369a1; }
        .role-blocked { background: #fee2e2; color: #991b1b; }

        .auth-overlay { position: fixed; top: 0; left: 0; right: 0; bottom: 0; background: #fcf8f8; z-index: 2000; display: flex; align-items: center; justify-content: center; padding: 1rem; }
        .auth-box { background: white; padding: 2rem; border-radius: 12px; border: 1px solid #ddd; box-shadow: 0 10px 25px rgba(0,0,0,0.1); width: 100%; max-width: 400px; text-align: center; }

        @media print {
            .hide-empty-print { display: none !important; }
            #invoiceContent input, #st1InvoiceContent input {
                border: none !important;
                background: transparent !important;
                box-shadow: none !important;
                padding: 0 !important;
            }
            #invoiceContent [contenteditable], #st1InvoiceContent [contenteditable] {
                border-bottom-color: transparent !important;
                outline: none !important;
            }
            body * { display: none !important; }
            #printWarehouseInvoiceModal.active, #printWarehouseInvoiceModal.active *,
            #printInvoiceModal.active, #printInvoiceModal.active *,
            #printSt1InvoiceModal.active, #printSt1InvoiceModal.active *,
            #printPackingModal.active, #printPackingModal.active *,
            #printProcurementModal.active, #printProcurementModal.active * {
                visibility: visible !important;
            }
            #printWarehouseInvoiceModal.active, #printInvoiceModal.active, #printSt1InvoiceModal.active, #printPackingModal.active, #printProcurementModal.active {
                position: absolute !important;
                left: 0 !important;
                top: 0 !important;
                width: 100% !important;
                height: auto !important;
                background: white !important;
                z-index: 99999 !important;
                margin: 0 !important;
                padding: 10mm 12mm !important;
                display: block !important;
            }
            #printWarehouseInvoiceModal.active *, #printInvoiceModal.active *, #printSt1InvoiceModal.active *, #printPackingModal.active * {
                display: revert !important;
            }
            #printWarehouseInvoiceModal.active table, #printInvoiceModal.active table, #printSt1InvoiceModal.active table, #printPackingModal.active table, #printProcurementModal.active table {
                display: table !important;
                width: 100% !important;
            }
            #printWarehouseInvoiceModal.active tr, #printInvoiceModal.active tr, #printSt1InvoiceModal.active tr, #printPackingModal.active tr, #printProcurementModal.active tr {
                display: table-row !important;
            }
            #printWarehouseInvoiceModal.active th, #printWarehouseInvoiceModal.active td,
            #printInvoiceModal.active th, #printInvoiceModal.active td,
            #printSt1InvoiceModal.active th, #printSt1InvoiceModal.active td,
            #printPackingModal.active th, #printPackingModal.active td,
            #printProcurementModal.active th, #printProcurementModal.active td {
                display: table-cell !important;
            }
            .modal-content {
                max-height: none !important;
                overflow: visible !important;
                border: none !important;
                box-shadow: none !important;
                padding: 0 !important;
                margin: 0 !important;
                width: 100% !important;
            }
            table { font-size: 0.75rem !important; page-break-inside: auto; }
            tr { page-break-inside: avoid; page-break-after: auto; }
            thead { display: table-header-group; }
            .no-print,
            .no-print *,
            #printWarehouseInvoiceModal.active .no-print,
            #printWarehouseInvoiceModal.active .no-print *,
            #printInvoiceModal.active .no-print,
            #printInvoiceModal.active .no-print *,
            #printSt1InvoiceModal.active .no-print,
            #printSt1InvoiceModal.active .no-print *,
            #printPackingModal.active .no-print,
            #printPackingModal.active .no-print *,
            #printProcurementModal.active .no-print,
            #printProcurementModal.active .no-print * {
                display: none !important;
                visibility: hidden !important;
                height: 0 !important;
                margin: 0 !important;
                padding: 0 !important;
            }
            @page { 
                size: A4 portrait; 
                margin: 0; 
            }
        }
    </style>
</head>
<body>

    <!-- ЭКРАН ВХОДА И РЕГИСТРАЦИИ -->
    <div class="auth-overlay" id="authOverlay">
        <div class="auth-box">
            <h2 style="color:var(--primary); margin-bottom:0.5rem;" id="authTitle">🌸 Роуз Гарден CRM</h2>
            <p style="font-size:0.85rem; color:#666; margin-bottom:1.5rem;">Войдите в систему сотрудника</p>

            <form onsubmit="handleAuthSubmit(event)">
                <div class="form-group" style="text-align:left;">
                    <label>Эл. почта (Email)</label>
                    <input type="email" id="authEmail" class="form-control" required placeholder="mgtir11@gmail.com">
                </div>
                <div class="form-group" style="text-align:left;">
                    <label>Пароль</label>
                    <input type="password" id="authPassword" class="form-control" required placeholder="******">
                </div>

                <div class="form-group" id="authNameGroup" style="text-align:left; display:none;">
                    <label>Ваше Имя / Фамилия</label>
                    <input type="text" id="authName" class="form-control" placeholder="Матевос Хачатурян">
                </div>

                <button type="submit" class="btn btn-success" style="width:100%; margin-top:0.5rem;" id="authSubmitBtn">Войти в CRM</button>
            </form>

            <div style="margin-top:1.2rem; font-size:0.85rem;">
                <span id="authToggleText">Нет аккаунта?</span> 
                <a href="#" onclick="toggleAuthMode()" style="color:var(--primary); font-weight:bold;" id="authToggleBtn">Зарегистрироваться</a>
            </div>
        </div>
    </div>

    <!-- ГЛАВНЫЙ ИНТЕРФЕЙС -->
    <header>
        <div class="header-container">
            <a href="#" class="logo">🌸 Роуз Гарден <span style="font-size:0.75rem; color:#888; font-weight:normal;">CRM и Склад</span></a>
            <div class="cloud-status">
                <span style="font-size:0.8rem;" id="currentUserInfo">👤 Загрузка...</span>
            </div>
            <div class="nav-actions">
                <button class="btn btn-outline btn-sm" onclick="openClientsModal()">👥 Клиенты</button>
                <button class="btn btn-outline btn-sm" onclick="openOrdersModal()">📋 Заказы</button>
                <button class="btn btn-outline btn-sm" onclick="openProcurementsModal()">🌿 Приход из теплицы</button>
                <button class="btn btn-outline btn-sm admin-only" onclick="openFinanceModal()">💰 Касса и P&L</button>
                <button class="btn btn-outline btn-sm admin-only" onclick="openAnalyticsModal()">📊 Аналитика</button>
                <button class="btn btn-outline btn-sm admin-only" onclick="openRolesModal()">👑 Доступы</button>
                <button class="btn btn-outline btn-sm admin-only" onclick="openBackupModal()">💾 Бэкап базы</button>
                <button class="btn btn-outline btn-sm" onclick="openBoxSettingsModal()" title="Справочник размеров и веса экспортных коробок">📦 Коробки</button>
                <button class="btn btn-sm" onclick="openAdminModal()">📦 Склад</button>
                <button class="btn btn-dark btn-sm" onclick="handleLogout()">Выйти</button>
            </div>
        </div>
    </header>

    <section class="hero">
        <h1>Склад и Витрина Цветов</h1>
        <p>Настоящие остатки склада и CRM-система для работы с оптовыми покупателями и экспорта.</p>
    </section>

    <div class="toolbar">
        <div class="search-box">
            <input type="text" id="searchInput" placeholder="Поиск по названию сорта..." oninput="renderCatalog()">
        </div>

        <div class="filter-row">
            <span class="filter-label">🏷️ Вид розы:</span>
            <div class="size-filter" id="typeFilters">
                <span class="size-chip active" onclick="filterType('ALL', this)">Все виды</span>
                <span class="size-chip" onclick="filterType('Одноголовая', this)">🌹 Одноголовые</span>
                <span class="size-chip" onclick="filterType('Кустовая', this)">🌿 Кустовые</span>
                <span class="size-chip" onclick="filterType('Эксклюзивная', this)">🌟 Эксклюзивные</span>
            </div>
        </div>

        <div class="filter-row">
            <span class="filter-label">🌸 Сорта роз:</span>
            <div class="size-filter" id="nameFilterChips"></div>
        </div>

        <div class="filter-row">
            <span class="filter-label">📏 Размер:</span>
            <div class="size-filter" id="sizeFilters">
                <span class="size-chip active" onclick="filterSize('ALL', this)">Все размеры</span>
                <span class="size-chip" onclick="filterSize('30', this)">30 см</span>
                <span class="size-chip" onclick="filterSize('40', this)">40 см</span>
                <span class="size-chip" onclick="filterSize('50', this)">50 см</span>
                <span class="size-chip" onclick="filterSize('60', this)">60 см</span>
                <span class="size-chip" onclick="filterSize('70', this)">70 см</span>
                <span class="size-chip" onclick="filterSize('80', this)">80 см</span>
                <span class="size-chip" onclick="filterSize('90', this)">90 см</span>
                <span class="size-chip" onclick="filterSize('100', this)">100 см</span>
            </div>
        </div>

        <div class="filter-row">
            <span class="filter-label">📐 Размер карточек:</span>
            <div class="size-filter" id="cardSizeFilters">
                <span class="size-chip" onclick="setCardSize('compact', this)">Компактные</span>
                <span class="size-chip active" onclick="setCardSize('medium', this)">Средние</span>
                <span class="size-chip" onclick="setCardSize('large', this)">Крупные</span>
            </div>
        </div>
    </div>

    <main class="catalog" id="catalogGrid"></main>

    <!-- Корзина Продаж -->
    <div class="cart-bar" id="cartBar" style="display: none;">
        <div class="cart-info">
            В заказе: <strong id="cartCount">0</strong> пачек
        </div>
        <div class="cart-actions" style="display:flex; gap:8px;">
            <button class="btn btn-success btn-sm" onclick="openSaveOrderModal()">💾 Оформить Сделку</button>
            <button class="btn btn-dark btn-sm" onclick="exportStockExcel()">📊 Excel (.xlsx)</button>
            <button class="btn btn-outline btn-sm" onclick="clearCart()">Очистить</button>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ОФОРМЛЕНИЯ СДЕЛКИ -->
    <div class="modal" id="saveOrderModal">
        <div class="modal-content" style="max-width: 750px;">
            <div class="modal-header">
                <h2 id="orderModalTitle">💾 Оформление Продажи Клиенту</h2>
                <button class="close-btn" onclick="closeSaveOrderModal()">&times;</button>
            </div>
            <form onsubmit="handleCheckoutSubmit(event)">
                <input type="hidden" id="editingOrderId" value="">
                <div class="form-row">
                    <div class="form-group" style="flex:2;">
                        <label>Выберите Клиента (Цены подставятся из персонального прайса)</label>
                        <select id="orderClientSelect" class="form-control" required onchange="onClientSelectChanged()">
                            <option value="">Загрузка клиентов...</option>
                        </select>
                    </div>
                    <div class="form-group" style="flex:1;">
                        <label>Статус Заказа</label>
                        <select id="orderStatusSelect" class="form-control">
                            <option value="Новый">Новый</option>
                            <option value="В работе">В работе</option>
                            <option value="Выполнен">Выполнен (Оплачен)</option>
                            <option value="Отменен">Отменен</option>
                        </select>
                    </div>
                    <div class="form-group" style="max-width:130px;">
                        <label>Коробок (шт.)</label>
                        <input type="number" id="orderTotalBoxesInput" class="form-control" min="0" placeholder="Авто">
                    </div>
                </div>

                <div style="background:#f8fafc; padding:1rem; border-radius:8px; margin-bottom:1rem; border:1px solid #cbd5e1;">
                    <h3>Состав заказа:</h3>
                    <div class="table-responsive">
                        <table>
                            <thead>
                                <tr><th>Сорт / Цветок</th><th>Валюта</th><th>Цена из прайса</th><th>Пачек</th><th>Сумма</th><th>Действия</th></tr>
                            </thead>
                            <tbody id="checkoutItemsTableBody"></tbody>
                        </table>
                    </div>

                    <div style="margin-top: 10px; display: flex; gap: 8px; align-items: center; flex-wrap: wrap;">
                        <select id="editAddFlowerSelect" class="form-control" style="flex:2; min-width:180px;"></select>
                        <input type="number" id="editAddPacksInput" class="form-control" value="10" style="width:90px;" placeholder="Пач">
                        <button type="button" class="btn btn-outline btn-sm" onclick="addFlowerToEditingOrder()">+ Добавить товар</button>
                    </div>

                    <hr style="margin:0.8rem 0; border:0; border-top:1px solid #ddd;">
                    <div style="font-size:1.1rem; font-weight:bold; text-align:right;">Итого: <span id="checkoutTotalSum" style="color:var(--primary);">0</span></div>
                </div>

                <div style="display:flex; gap:8px;">
                    <button type="submit" class="btn btn-success" style="flex:1;">Сохранить Сделку</button>
                    <button type="button" class="btn btn-dark" onclick="closeSaveOrderModal()">Отмена</button>
                </div>
            </form>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ПЕРСОНАЛЬНЫХ ЦЕН КЛИЕНТА -->
    <div class="modal" id="clientPricesModal">
        <div class="modal-content" style="max-width: 800px;">
            <div class="modal-header">
                <h2>Персональные Цены Клиента: <span id="pricingClientName" style="color:var(--primary);"></span></h2>
                <button class="close-btn" onclick="closeClientPricesModal()">&times;</button>
            </div>
            <input type="hidden" id="pricingClientId" value="">
            <p style="font-size: 0.85rem; color: #666; margin-bottom: 1rem;">
                Укажите точную цену за единицу (штуку) для этого клиента. Все счета и инвойсы будут формироваться строго по этим ценам.
            </p>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>Вид и Длина (Категория / Размер)</th>
                            <th>Цена AMD (֏)</th>
                            <th>Цена USD ($)</th>
                            <th>Цена EUR (€)</th>
                            <th>Текущая Валюта</th>
                        </tr>
                    </thead>
                    <tbody id="clientPricesTableBody"></tbody>
                </table>
            </div>
            <div style="margin-top: 1.5rem; display: flex; gap: 8px;">
                <button type="button" class="btn btn-success" onclick="saveClientPrices()">💾 Сохранить цены клиента</button>
                <button type="button" class="btn btn-dark" onclick="closeClientPricesModal()">Закрыть</button>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ПРОДАЖ ПО КЛИЕНТУ -->
    <div class="modal" id="clientSalesModal">
        <div class="modal-content" style="max-width: 950px;">
            <div class="modal-header">
                <h2>📊 История продаж: <span id="clientSalesTitleName" style="color:var(--primary);"></span></h2>
                <button class="close-btn" onclick="closeClientSalesModal()">&times;</button>
            </div>

            <!-- Сводные карточки продаж клиента -->
            <div class="fin-cards" style="margin-bottom: 1.2rem;">
                <div class="fin-card">
                    <h4>Всего заказов</h4>
                    <div class="num" id="clientSalesOrdersCount">0</div>
                </div>
                <div class="fin-card">
                    <h4>Объем цветов</h4>
                    <div class="num" style="font-size:1.25rem;" id="clientSalesVolume">0 пач. / 0 шт.</div>
                </div>
                <div class="fin-card income">
                    <h4>Общая сумма выкупа</h4>
                    <div class="num" style="font-size:1.25rem;" id="clientSalesTotalMoney">0 ֏</div>
                </div>
            </div>

            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:0.8rem; flex-wrap:wrap; gap:8px;">
                <h3 style="font-size:1rem; color:#333;">Список заказов клиента:</h3>
                <button class="btn btn-dark btn-sm" onclick="exportClientSalesExcel()">📊 Выгрузить в Excel (.xlsx)</button>
            </div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th>№ Заказа</th>
                            <th>Дата</th>
                            <th style="text-align:center;">Пачек</th>
                            <th style="text-align:center;">Штук</th>
                            <th>Сумма</th>
                            <th>Статус</th>
                            <th style="text-align:center;">Документы</th>
                        </tr>
                    </thead>
                    <tbody id="clientSalesTableBody"></tbody>
                </table>
            </div>

            <div style="margin-top: 1.5rem; display: flex; justify-content: flex-end;">
                <button type="button" class="btn btn-dark" onclick="closeClientSalesModal()">Закрыть</button>
            </div>
        </div>
    </div>

    <!-- СТАНДАРТНЫЙ КОММЕРЧЕСКИЙ ИНВОЙС НА АНГЛИЙСКОМ (С РУЧНЫМ НОМЕРОМ И ДАТОЙ) -->
    <div class="modal" id="printInvoiceModal">
        <div class="modal-content" style="max-width: 780px; padding: 2rem; background: #fff;">
            
            <div id="invoiceContent" contenteditable="true" spellcheck="false" style="color:#000; font-size: 0.9rem; outline:none;">
                <div style="margin-bottom:0.8rem; border-bottom: 1px solid #ccc; padding-bottom: 8px;">
                    <h2 style="font-size: 1.6rem; font-weight: bold; margin: 0; color: #000; letter-spacing: 0.5px;">INVOICE</h2>
                </div>

                <div style="display:flex; justify-content:flex-end; margin-bottom:1rem; font-size: 0.9rem; text-align:right;">
                    <div>
                        <p style="margin-bottom: 6px;"><strong>Invoice Number:</strong> <input type="text" id="customInvNumber" value="ORD-048945" style="width: 140px; padding: 2px; font-weight: bold; border: 1px solid #ccc; border-radius: 4px; text-align: right;"></p>
                        <p><strong>Date:</strong> <input type="text" id="customInvDate" value="27/10/2026" style="width: 120px; padding: 2px; font-weight: bold; border: 1px solid #ccc; border-radius: 4px; text-align: right;"></p>
                    </div>
                </div>

                <div style="display:flex; justify-content:space-between; margin-bottom:1.5rem; font-size: 0.85rem; line-height: 1.5;">
                    <div style="width: 48%;">
                        <p style="font-weight: bold; font-size: 0.95rem; margin-bottom: 4px;">Rose Garden LLC</p>
                        <p>Tax Code: 02927742</p>
                        <p>Phone Number: +374 33 058 058</p>
                        <p>e-mail: info@rosegarden.am</p>
                        <p>Address: Armenia Yerevan Koryun 19</p>
                    </div>
                    <div style="width: 48%;">
                        <p style="font-weight: bold; font-size: 0.85rem;">Bill to:</p>
                        <p id="invClientNameRow" style="font-weight: bold; font-size: 0.95rem; display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span id="invClientName" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;" title="Можно отредактировать перед печатью">---</span>
                            <button type="button" contenteditable="false" class="btn btn-outline btn-sm no-print" style="padding:1px 6px; font-size:0.75rem;" onclick="translateInvoiceText('invClientName', 'en')" title="Перевести имя на английский">🌐 EN</button>
                        </p>
                        <p id="invClientRegRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Registr No.</span> 
                            <span id="invClientReg" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="invClientLicenseRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Main License No.</span> 
                            <span id="invClientLicense" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="invClientDcciRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>DCCI No.</span> 
                            <span id="invClientDcci" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="invClientAddressRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Address:</span>
                            <span id="invClientAddress" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;" title="Можно отредактировать перед печатью">---</span>
                            <button type="button" contenteditable="false" class="btn btn-outline btn-sm no-print" style="padding:1px 6px; font-size:0.75rem;" onclick="translateInvoiceText('invClientAddress', 'en')" title="Перевести адрес на английский">🌐 EN</button>
                        </p>
                    </div>
                </div>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1.5rem; border: 1px solid #333; font-size: 0.85rem;">
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px; width: 50%;"><strong>Amount Total</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right; width: 25%; font-weight: bold;"><span id="invTopAmountUsd">$0,00</span></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; width: 25%;">Total Value of Flowers</td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Total Units</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right; font-weight: bold;"><span id="invTopTotalUnits">0</span></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;">Total Number of Flowers</td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Bruto kg</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="inputBruto" value="174,8" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px;"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;"></td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Neto kg</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="inputNeto" value="143,45" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px;"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;"></td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Total Boxes</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="inputBoxes" value="11" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px; font-weight: bold;" oninput="recalcInvoiceBrutoWeight('en')"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;">Total Number of Boxes</td>
                    </tr>

                </table>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1rem; border: 1px solid #333; font-size: 0.85rem;">
                    <thead>
                        <tr style="background:#2b579a; color: white;">
                            <th style="border:1px solid #333; padding:6px 8px; text-align:left;">Description</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:center; width: 60px;">SM</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:center; width: 80px;">Quantity</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:right; width: 90px;">Price</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:right; width: 100px;">Cost</th>
                        </tr>
                    </thead>
                    <tbody id="invItemsTableBody"></tbody>
                </table>

                <div style="margin-top:0.5rem; font-size:0.85rem; padding-bottom: 0.5rem;">
                    <div contenteditable="true" style="outline:none; border-bottom:1px dashed #ccc; min-height:1.5rem; width:100%;" title="Кликните, чтобы ввести примечание или текст"></div>
                </div>

                <div style="display:flex; justify-content:space-between; margin-top:3rem; font-size:0.9rem; page-break-inside: avoid;">
                    <div><p>Director</p></div>
                    <div style="text-align:right;"><p>Armen Aghababyan</p></div>
                </div>
            </div>

            <div style="display:flex; gap:10px; margin-top:2rem;" class="no-print">
                <button class="btn btn-success" style="flex:1;" onclick="window.print()">🖨️ Печать / Сохранить в PDF</button>
                <button class="btn btn-dark" onclick="closePrintModal()">Закрыть</button>
            </div>
        </div>
    </div>

    <!-- РУССКИЙ ИНВОЙС ДЛЯ СТ-1 (С ОТСТУПОМ 6 СМ СВЕРХУ) -->
    <div class="modal" id="printSt1InvoiceModal">
        <div class="modal-content" style="max-width: 780px; padding: 2rem; background: #fff;">

            
            <div id="st1InvoiceContent" contenteditable="true" spellcheck="false" style="color:#000; font-size: 0.9rem; outline:none;">
                <div style="margin-bottom:0.8rem; border-bottom: 1px solid #ccc; padding-bottom: 8px;">
                    <h2 style="font-size: 1.6rem; font-weight: bold; margin: 0; color: #000; letter-spacing: 0.5px;">ИНВОЙС</h2>
                </div>

                <div style="display:flex; justify-content:flex-end; margin-bottom:1rem; font-size: 0.9rem; text-align:right;">
                    <div>
                        <p style="margin-bottom: 4px;"><strong>№ инвойса:</strong> <span id="st1InvOrderId">---</span></p>
                        <p><strong>Дата:</strong> <span id="st1InvOrderDate">---</span></p>
                    </div>
                </div>

                <div style="display:flex; justify-content:space-between; margin-bottom:1.5rem; font-size: 0.85rem; line-height: 1.5;">
                    <div style="width: 48%;">
                        <p style="font-weight: bold; font-size: 0.95rem; margin-bottom: 4px;">ООО «Росе Гарден»</p>
                        <p>Налоговый код (ИНН): 02927742</p>
                        <p>Телефон: +374 33 058 058</p>
                        <p>Email: info@rosegarden.am</p>
                        <p>Адрес: Армения, г. Ереван, ул. Корюна 19</p>
                    </div>
                    <div style="width: 48%;">
                        <p style="font-weight: bold; font-size: 0.85rem;">Покупатель (Получатель):</p>
                        <p id="st1InvClientNameRow" style="font-weight: bold; font-size: 0.95rem; display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span id="st1InvClientName" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;" title="Можно отредактировать перед печатью">---</span>
                            <button type="button" contenteditable="false" class="btn btn-outline btn-sm no-print" style="padding:1px 6px; font-size:0.75rem;" onclick="translateInvoiceText('st1InvClientName', 'ru')" title="Перевести имя на русский">🌐 RU</button>
                        </p>
                        <p id="st1InvClientRegRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Регистрационный №:</span> 
                            <span id="st1InvClientReg" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="st1InvClientLicenseRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Лицензия №:</span> 
                            <span id="st1InvClientLicense" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="st1InvClientDcciRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Таможенный код:</span> 
                            <span id="st1InvClientDcci" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;">---</span>
                        </p>
                        <p id="st1InvClientAddressRow" style="display:flex; align-items:flex-start; gap:4px; flex-wrap:wrap;">
                            <span>Адрес:</span>
                            <span id="st1InvClientAddress" contenteditable="true" oninput="checkEmptyPrint(this)" style="outline:none; border-bottom:1px dashed transparent; min-width:80px; flex:1;" title="Можно отредактировать перед печатью">---</span>
                            <button type="button" contenteditable="false" class="btn btn-outline btn-sm no-print" style="padding:1px 6px; font-size:0.75rem;" onclick="translateInvoiceText('st1InvClientAddress', 'ru')" title="Перевести адрес на русский">🌐 RU</button>
                        </p>
                    </div>
                </div>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1.5rem; border: 1px solid #333; font-size: 0.85rem;">
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px; width: 50%;"><strong>Общая стоимость</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right; width: 25%; font-weight: bold;"><span id="st1InvTopAmount">$0,00</span></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; width: 25%;">Сумма</td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Общее кол-во штук</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right; font-weight: bold;"><span id="st1InvTopUnits">0</span></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;">Штук</td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Брутто (кг)</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="st1InputBruto" value="174,8" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px;"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;"></td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Нетто (кг)</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="st1InputNeto" value="143,45" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px;"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;"></td>
                    </tr>
                    <tr>
                        <td style="border: 1px solid #333; padding: 6px 10px;"><strong>Всего мест (коробок)</strong></td>
                        <td style="border: 1px solid #333; padding: 6px 10px; text-align: right;"><input type="text" id="st1InputBoxes" value="11" style="width: 80px; text-align: right; border: 1px solid #ccc; padding: 2px; font-weight: bold;" oninput="recalcInvoiceBrutoWeight('ru')"></td>
                        <td style="border: 1px solid #333; padding: 6px 10px;">Коробок</td>
                    </tr>

                </table>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1rem; border: 1px solid #333; font-size: 0.85rem;">
                    <thead>
                        <tr style="background:#2b579a; color: white;">
                            <th style="border:1px solid #333; padding:6px 8px; text-align:left; width: 110px;">Наименование</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:left;">Сорт / Вид</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:center; width: 60px;">Размер (см)</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:center; width: 80px;">Количество</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:right; width: 90px;">Цена</th>
                            <th style="border:1px solid #333; padding:6px 8px; text-align:right; width: 100px;">Сумма</th>
                        </tr>
                    </thead>
                    <tbody id="st1InvItemsTableBody"></tbody>
                </table>

                <div style="margin-top:0.5rem; font-size:0.85rem; padding-bottom: 0.5rem;">
                    <div contenteditable="true" style="outline:none; border-bottom:1px dashed #ccc; min-height:1.5rem; width:100%;" title="Кликните, чтобы ввести примечание или текст"></div>
                </div>

                <div style="display:flex; justify-content:space-between; margin-top:3rem; font-size:0.9rem; page-break-inside: avoid;">
                    <div><p>Директор: Армен Агабабян</p></div>
                    <div style="text-align:right;"><p>М.П. (Печать)</p></div>
                </div>
            </div>

            <div style="display:flex; gap:10px; margin-top:2rem;" class="no-print">
                <button class="btn btn-success" style="flex:1;" onclick="window.print()">🖨️ Печать ST-1 Инвойса</button>
                <button class="btn btn-dark" onclick="closeSt1PrintModal()">Закрыть</button>
            </div>
        </div>
    </div>

    <!-- СКЛАДСКОЙ ИНВОЙС НА АНГЛИЙСКОМ -->
    <div class="modal" id="printWarehouseInvoiceModal">
        <div class="modal-content" style="max-width: 750px; padding: 1.5rem;">
            <div style="display:flex; justify-content:flex-end; margin-bottom:0.5rem;" class="no-print">
                <button class="close-btn" onclick="closeWarehouseInvoiceModal()">&times;</button>
            </div>
            
            <div id="warehouseInvoiceContent" style="color:#000;">
                <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-bottom:1.5rem;">
                    <div>
                        <h2 style="color:var(--accent); font-size:1.4rem; margin-bottom:2px;">ROSE GARDEN GREENHOUSE</h2>
                        <p style="font-size:0.8rem; color:#555;">Armenia, Kotayk Region, Hrazdan<br>Greenhouse Warehouse Assembly List</p>
                    </div>
                    <div style="text-align:right;">
                        <h3 style="font-size:1.2rem; color:#333; margin-bottom:2px;">WAREHOUSE ASSEMBLY LIST</h3>
                        <p style="font-size:0.9rem;"><strong>Order №:</strong> <span id="whInvOrderId">---</span></p>
                        <p style="font-size:0.9rem;"><strong>Date:</strong> <span id="whInvOrderDate">---</span></p>
                    </div>
                </div>

                <div style="background:#f8fafc; padding:10px; border-radius:6px; margin-bottom:1.2rem; font-size:0.9rem;">
                    <p><strong>Consignee (Client):</strong> <span id="whInvClientName" style="font-weight:bold;">---</span></p>
                </div>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1rem;">
                    <thead>
                        <tr style="background:#f1f5f9;">
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center;">№</th>
                            <th style="border:1px solid #cbd5e1; padding:6px;">Variety Description & Size</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center;">Packs</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center;">Pcs / Pack</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:right;">Total Pieces</th>
                        </tr>
                    </thead>
                    <tbody id="whInvItemsTableBody"></tbody>
                </table>

                <div style="display:flex; justify-content:space-between; margin-bottom:1rem; font-weight:bold; font-size:0.95rem;">
                    <div>Total Packs: <span id="whInvTotalPacks" style="color:var(--accent);">0</span> packs</div>
                    <div>Total Pieces: <span id="whInvTotalPieces" style="color:var(--accent);">0</span> pcs.</div>
                </div>

                <div id="whInvCategorySummary" style="background:#f8fafc; padding:8px 10px; border-radius:6px; margin-bottom:1.5rem; font-size:0.8rem; border:1px solid #cbd5e1;"></div>

                <div style="display:flex; justify-content:space-between; margin-top:2rem; font-size:0.9rem; border-top:1px dashed #ccc; padding-top:1rem;">
                    <div><p>Warehouse Packer: ___________________</p></div>
                    <div><p>Manager / Supervisor: ___________________</p></div>
                </div>
            </div>

            <div style="display:flex; gap:10px; margin-top:2rem;" class="no-print">
                <button class="btn btn-success" style="flex:1;" onclick="window.print()">🖨️ Print Warehouse List</button>
                <button class="btn btn-dark" onclick="closeWarehouseInvoiceModal()">Close</button>
            </div>
        </div>
    </div>

    <!-- PACKING LIST -->
    <div class="modal" id="printPackingModal">
        <div class="modal-content" style="max-width: 750px; padding: 1.5rem;">
            <div class="modal-header no-print">
                <h2>📦 Packing List</h2>
                <button class="close-btn" onclick="closePackingModal()">&times;</button>
            </div>
            
            <div id="packingContent" style="color:#000;">
                <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-bottom:1.5rem;">
                    <div>
                        <h2 style="color:var(--accent); font-size:1.4rem;">ROSE GARDEN GREENHOUSE</h2>
                        <p style="font-size:0.8rem; color:#555;">Armenia, Kotayk Region, Hrazdan<br>Export Logistics Department</p>
                    </div>
                    <div style="text-align:right;">
                        <h3 style="font-size:1.2rem; color:#333;">PACKING LIST</h3>
                        <p style="font-size:0.9rem;"><strong>Order №:</strong> <span id="packOrderId">---</span></p>
                        <p style="font-size:0.9rem;"><strong>Date:</strong> <span id="packOrderDate">---</span></p>
                    </div>
                </div>

                <div style="background:#f8fafc; padding:10px; border-radius:6px; margin-bottom:1.2rem; font-size:0.9rem;">
                    <p><strong>Consignee:</strong> <span id="packClientName" style="font-weight:bold;">---</span></p>
                </div>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1.5rem;">
                    <thead>
                        <tr style="background:#f1f5f9;">
                            <th style="border:1px solid #cbd5e1; padding:8px;">Box / Position</th>
                            <th style="border:1px solid #cbd5e1; padding:8px;">Variety Description</th>
                            <th style="border:1px solid #cbd5e1; padding:8px; text-align:center;">Packs</th>
                            <th style="border:1px solid #cbd5e1; padding:8px; text-align:center;">Status</th>
                        </tr>
                    </thead>
                    <tbody id="packItemsTableBody"></tbody>
                </table>

                <div style="display:flex; justify-content:space-between; flex-wrap:wrap; gap:10px; margin-bottom:1.5rem; background:#f8fafc; padding:10px 14px; border-radius:6px; border:1px solid #cbd5e1; font-size:0.9rem;">
                    <div>Всего пачек: <strong id="packTotalPacks" style="color:var(--accent);">0</strong> packs</div>
                    <div>Всего коробок: <strong id="packTotalBoxes">0</strong> boxes</div>
                    <div>Размер коробки: <strong id="packBoxDimensions">130 × 40 × 28 cm</strong></div>
                    <div>Вес тары (1 кор.): <strong id="packBoxWeight">2.8 kg</strong></div>
                </div>

                <div style="display:flex; justify-content:space-between; margin-top:3rem; font-size:0.9rem; border-top:1px dashed #ccc; padding-top:1rem;">
                    <div><p>Packer: ___________________</p></div>
                    <div><p>Controller: ___________________</p></div>
                </div>
            </div>

            <div style="display:flex; gap:10px; margin-top:2rem;" class="no-print">
                <button class="btn btn-success" style="flex:1;" onclick="window.print()">🖨️ Print Packing List</button>
                <button class="btn btn-dark" onclick="closePackingModal()">Close</button>
            </div>
        </div>
    </div>

    <!-- АКТ ПРИХОДА ИЗ ТЕПЛИЦЫ НА СКЛАД (ПЕЧАТНЫЙ СКЛАДСКОЙ ДОКУМЕНТ) -->
    <div class="modal" id="printProcurementModal">
        <div class="modal-content" style="max-width: 750px; padding: 1.5rem;">
            <div style="display:flex; justify-content:flex-end; margin-bottom:0.5rem;" class="no-print">
                <button class="close-btn" onclick="closePrintProcurementModal()">&times;</button>
            </div>

            <div id="printProcurementContent" style="color:#000;">
                <div style="display:flex; justify-content:space-between; align-items:flex-start; margin-bottom:1.5rem; border-bottom: 2px solid #2e7d32; padding-bottom: 10px;">
                    <div>
                        <h2 style="color:var(--accent); font-size:1.4rem; margin-bottom:2px;">ROSE GARDEN GREENHOUSE</h2>
                        <p style="font-size:0.8rem; color:#555;">Армения, Котайкский марз, г. Раздан<br>Тепличный комплекс «Росе Гарден»</p>
                    </div>
                    <div style="text-align:right;">
                        <h3 style="font-size:1.2rem; color:#333; margin-bottom:2px;">АКТ ПРИХОДА НА СКЛАД</h3>
                        <p style="font-size:0.9rem;"><strong>№ документа:</strong> <span id="prPrintDocNum">---</span></p>
                        <p style="font-size:0.9rem;"><strong>Дата прихода:</strong> <span id="prPrintDate">---</span></p>
                    </div>
                </div>

                <div style="background:#f8fafc; padding:10px 14px; border-radius:6px; margin-bottom:1.2rem; font-size:0.9rem; border:1px solid #cbd5e1;">
                    <p><strong>Источник поступления (Парник / Теплица):</strong> <span id="prPrintSupplier" style="font-weight:bold; color:var(--accent);">---</span></p>
                </div>

                <table style="width:100%; border-collapse:collapse; margin-bottom:1rem;">
                    <thead>
                        <tr style="background:#f1f5f9;">
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center; width:40px;">№</th>
                            <th style="border:1px solid #cbd5e1; padding:6px;">Сорт розы и длина (см)</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center; width:110px;">Кол-во пачек</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:center; width:100px;">Штук в пачке</th>
                            <th style="border:1px solid #cbd5e1; padding:6px; text-align:right; width:120px;">Всего штук</th>
                        </tr>
                    </thead>
                    <tbody id="prPrintItemsTableBody"></tbody>
                </table>

                <div style="display:flex; justify-content:space-between; margin-bottom:1rem; font-weight:bold; font-size:0.95rem; background:#f8fafc; padding:8px 12px; border-radius:6px; border:1px solid #cbd5e1;">
                    <div>Всего оприходовано пачек: <span id="prPrintTotalPacks" style="color:var(--accent);">0</span> пач.</div>
                    <div>Всего оприходовано цветов: <span id="prPrintTotalPieces" style="color:var(--accent);">0</span> шт.</div>
                </div>

                <div id="prPrintCategorySummary" style="background:#f8fafc; padding:8px 10px; border-radius:6px; margin-bottom:1.5rem; font-size:0.8rem; border:1px solid #cbd5e1;"></div>

                <div style="display:flex; justify-content:space-between; margin-top:2.5rem; font-size:0.9rem; border-top:1px dashed #ccc; padding-top:1rem;">
                    <div><p>Агроном / Сдал (Теплица): ___________________</p></div>
                    <div><p>Заведующий складом / Принял: ___________________</p></div>
                </div>
            </div>

            <div style="display:flex; gap:10px; margin-top:2rem;" class="no-print">
                <button class="btn btn-success" style="flex:1;" onclick="window.print()">🖨️ Распечатать складской акт</button>
                <button class="btn btn-dark" onclick="closePrintProcurementModal()">Закрыть</button>
            </div>
        </div>
    </div>

        <!-- МОДАЛЬНОЕ ОКНО ПАРАМЕТРОВ И ВЕСА КОРОБОК (ТАРА) -->
    <div class="modal" id="boxSettingsModal">
        <div class="modal-content" style="max-width: 760px;">
            <div class="modal-header">
                <h2>📦 Параметры экспортных коробок (Тара)</h2>
                <button class="close-btn" onclick="closeBoxSettingsModal()">&times;</button>
            </div>

            <p style="font-size:0.88rem; color:#666; margin-bottom:1.2rem;">
                Здесь хранятся стандарты размеров и веса пустых коробок для экспорта роз. Эти параметры используются при упаковке и автоматическом расчете веса брутто.
            </p>

            <form onsubmit="handleSaveBoxSettings(event)">
                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:10px; padding:1.2rem; margin-bottom:1.2rem;">
                    <h3 style="font-size:1.05rem; color:var(--primary); margin-bottom:1rem;">Основная стандартная коробка (Default)</h3>
                    
                    <div class="form-row">
                        <div class="form-group">
                            <label>Длина коробки (см)</label>
                            <input type="number" id="boxLength" class="form-control" value="130" required oninput="calcBoxVolumeAndSummary()">
                        </div>
                        <div class="form-group">
                            <label>Ширина коробки (см)</label>
                            <input type="number" id="boxWidth" class="form-control" value="40" required oninput="calcBoxVolumeAndSummary()">
                        </div>
                        <div class="form-group">
                            <label>Высота коробки (см)</label>
                            <input type="number" id="boxHeight" class="form-control" value="28" required oninput="calcBoxVolumeAndSummary()">
                        </div>
                    </div>

                    <div class="form-row">
                        <div class="form-group">
                            <label>Вес пустой коробки (тары), кг</label>
                            <input type="number" id="boxWeightKg" class="form-control" value="2.8" step="0.05" required oninput="calcBoxVolumeAndSummary()">
                        </div>
                        <div class="form-group">
                            <label>Вместимость (пачек в 1 коробку)</label>
                            <input type="number" id="boxCapacityPacks" class="form-control" value="20" placeholder="напр. 15-20 пач.">
                        </div>
                        <div class="form-group">
                            <label>Объем 1 коробки (м³)</label>
                            <input type="text" id="boxVolumeM3" class="form-control" value="0.146 м³" readonly style="background:#eef2f5; font-weight:bold;">
                        </div>
                    </div>
                </div>

                <!-- Памятка по типам коробок -->
                <div style="background:#fff; border:1px solid #e2e8f0; border-radius:10px; padding:1rem; margin-bottom:1.2rem;">
                    <h4 style="font-size:0.92rem; color:#333; margin-bottom:0.6rem;">📋 Стандартные размеры экспортных коробок:</h4>
                    <div class="table-responsive">
                        <table style="font-size:0.83rem;">
                            <thead>
                                <tr style="background:#f1f5f9;">
                                    <th>Тип тары</th>
                                    <th>Габариты (Д × Ш × В), см</th>
                                    <th>Объем (м³)</th>
                                    <th>Вес тары</th>
                                    <th>Подходит для роз</th>
                                </tr>
                            </thead>
                            <tbody>
                                <tr>
                                    <td><strong>Стандартная (AA)</strong></td>
                                    <td>130 × 40 × 28 см</td>
                                    <td>0.146 м³</td>
                                    <td>2.80 кг</td>
                                    <td>50 см, 60 см, 70 см</td>
                                </tr>
                                <tr>
                                    <td><strong>Удлиненная (Long)</strong></td>
                                    <td>130 × 40 × 32 см</td>
                                    <td>0.166 м³</td>
                                    <td>3.10 кг</td>
                                    <td>70 см, 80 см, 90 см</td>
                                </tr>
                                <tr>
                                    <td><strong>Короткая (Half)</strong></td>
                                    <td>100 × 40 × 25 см</td>
                                    <td>0.100 м³</td>
                                    <td>2.20 кг</td>
                                    <td>30 см, 40 см, кустовые</td>
                                </tr>
                            </tbody>
                        </table>
                    </div>
                </div>

                <div style="display:flex; justify-content:space-between; align-items:center;">
                    <button type="submit" class="btn btn-success">💾 Сохранить параметры коробки</button>
                    <button type="button" class="btn btn-dark" onclick="closeBoxSettingsModal()">Закрыть</button>
                </div>
            </form>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО РЕЗЕРВНОГО КОПИРОВАНИЯ И ВОССТАНОВЛЕНИЯ БАЗЫ -->
    <div class="modal" id="backupModal">
        <div class="modal-content" style="max-width: 680px;">
            <div class="modal-header">
                <h2>💾 Резервное копирование и восстановление базы (Бэкап)</h2>
                <button class="close-btn" onclick="closeBackupModal()">&times;</button>
            </div>

            <p style="font-size:0.9rem; color:#555; margin-bottom:1.5rem;">
                Здесь можно в один клик сохранить полную копию всей CRM (склад роз, все клиенты, персональные прайсы, история заказов, акты прихода и пользователи) на компьютер или флешку, а также восстановить данные из сохранённого файла.
            </p>

            <div style="display:flex; flex-direction:column; gap:1.2rem;">
                <!-- Блок создания копии -->
                <div style="background:#f8fafc; border:1px solid #cbd5e1; border-radius:10px; padding:1.2rem;">
                    <h3 style="font-size:1.05rem; color:#1e293b; margin-bottom:0.4rem;">📥 Скачать полный бэкап (.json)</h3>
                    <p style="font-size:0.83rem; color:#64748b; margin-bottom:0.9rem;">
                        Файл будет содержать все таблицы в формате JSON с текущей датой и временем.
                    </p>
                    <button class="btn btn-success" style="width:100%;" onclick="downloadDatabaseBackup()">
                        ⬇️ Скачать резервную копию базы данных
                    </button>
                </div>

                <!-- Блок восстановления -->
                <div style="background:#fff7ed; border:1px solid #fed7aa; border-radius:10px; padding:1.2rem;">
                    <h3 style="font-size:1.05rem; color:#9a3412; margin-bottom:0.4rem;">📤 Восстановление базы из файла</h3>
                    <p style="font-size:0.83rem; color:#7c2d12; margin-bottom:0.9rem;">
                        Внимание: загрузка бэкапа заменит текущие таблицы в Firebase данными из выбранного файла бэкапа.
                    </p>
                    <label class="btn btn-danger" style="width:100%; cursor:pointer; margin:0;">
                        📂 Выбрать файл бэкапа (.json) и восстановить
                        <input type="file" id="backupFileInput" accept=".json" style="display:none;" onchange="restoreDatabaseBackup(event)">
                    </label>
                </div>
            </div>

            <div style="margin-top:1.5rem; text-align:right;">
                <button class="btn btn-dark" onclick="closeBackupModal()">Закрыть</button>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО КЛИЕНТОВ -->
    <div class="modal" id="clientsModal">
        <div class="modal-content" style="max-width: 950px;">
            <div class="modal-header">
                <h2>👥 База Клиентов и Контрагентов</h2>
                <button class="close-btn" onclick="closeClientsModal()">&times;</button>
            </div>
            <div style="display:flex; justify-content:space-between; margin-bottom:1rem; flex-wrap:wrap; gap:10px;">
                <input type="text" id="clientSearchInput" class="form-control" style="max-width:300px;" placeholder="Поиск клиентов..." oninput="renderClientsTable()">
                <button class="btn btn-sm btn-success" onclick="openAddClientForm()">+ Новый Клиент</button>
            </div>

            <div id="addClientSection" style="display:none; background:#f9f9f9; padding:1.2rem; border-radius:8px; margin-bottom:1.2rem; border:1px solid #ddd;">
                <h3 style="margin-bottom:0.8rem; color:var(--primary);" id="clientFormTitle">Добавить Клиента</h3>
                <form onsubmit="handleSaveClient(event)">
                    <input type="hidden" id="clientId" value="">
                    <div class="form-row">
                        <div class="form-group"><label>Название / Имя</label><input type="text" id="clientName" class="form-control" required placeholder="ООО Цветочный Рай"></div>
                        <div class="form-group"><label>Телефон</label><input type="text" id="clientPhone" class="form-control" required placeholder="+374 99 000000"></div>
                        <div class="form-group"><label>Город / Страна</label><input type="text" id="clientCity" class="form-control" placeholder="Алматы, Казахстан"></div>
                    </div>
                    <div class="form-row">
                        <div class="form-group"><label>Рег. номер (Tax/Reg No)</label><input type="text" id="clientRegNo" class="form-control" placeholder="2599653"></div>
                        <div class="form-group"><label>Лицензия №</label><input type="text" id="clientLicense" class="form-control" placeholder="1179218"></div>
                        <div class="form-group"><label>Таможенный код (DCCI)</label><input type="text" id="clientDcci" class="form-control" placeholder="457202"></div>
                        <div class="form-group"><label>Адрес</label><input type="text" id="clientAddress" class="form-control" placeholder="ул. Центральная 1"></div>
                    </div>
                    <div class="form-group" style="margin-top:0.5rem; margin-bottom:1rem;">
                        <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-weight:600; color:var(--primary);">
                            <input type="checkbox" id="clientForceTenPcs" style="width:18px; height:18px; cursor:pointer;">
                            <span>Продавать все пачки по 10 шт. (включая одноголовые розы)</span>
                        </label>
                    </div>
                    <div style="display:flex; gap:8px;">
                        <button type="submit" class="btn btn-sm btn-success">Сохранить</button>
                        <button type="button" class="btn btn-dark btn-sm" onclick="closeAddClientForm()">Отмена</button>
                    </div>
                </form>
            </div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr><th>Клиент / Компания</th><th>Телефон</th><th>Город / Страна</th><th style="text-align:center;">Продажи</th><th style="text-align:center;">Прайс</th><th>Действия</th></tr>
                    </thead>
                    <tbody id="clientsTableBody"></tbody>
                </table>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ЗАКАЗОВ -->
    <div class="modal" id="ordersModal">
        <div class="modal-content" style="max-width: 1100px;">
            <div class="modal-header">
                <h2>📋 История Заказов и Экспортных Сделок</h2>
                <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
                    <label class="btn btn-success btn-sm" style="margin:0; cursor:pointer;" title="Загрузить заказ из Excel-файла (Список для инвойса / По коробкам)">
                        📥 Загрузить продажу из Excel
                        <input type="file" id="orderExcelFileInput" accept=".xlsx, .xls, .csv" style="display:none;" onchange="importOrderFromExcel(event)">
                    </label>
                    <button class="btn btn-dark btn-sm" onclick="exportOrdersExcel()">📊 Выгрузить заказы в Excel</button>
                    <button class="close-btn" onclick="closeOrdersModal()">&times;</button>
                </div>
            </div>

            <!-- Панель поиска, фильтрации и сортировки заказов -->
            <div style="display:flex; gap:10px; margin-bottom:1rem; flex-wrap:wrap; align-items:center; background:#f8fafc; padding:0.8rem 1rem; border-radius:8px; border:1px solid #cbd5e1;">
                <div style="flex:2; min-width:200px;">
                    <input type="text" id="orderSearchInput" class="form-control" placeholder="🔍 Поиск по номеру или клиенту..." oninput="renderOrdersTable()">
                </div>
                <div style="display:flex; align-items:center; gap:6px;">
                    <span style="font-size:0.85rem; font-weight:bold; color:#555; white-space:nowrap;">Статус:</span>
                    <select id="orderStatusFilter" class="form-control" style="width:140px; padding:4px 8px;" onchange="renderOrdersTable()">
                        <option value="ALL">Все статусы</option>
                        <option value="Новый">Новый</option>
                        <option value="В работе">В работе</option>
                        <option value="Выполнен">Выполнен</option>
                        <option value="Отменен">Отменен</option>
                    </select>
                </div>
                <div style="display:flex; align-items:center; gap:6px;">
                    <span style="font-size:0.85rem; font-weight:bold; color:#555; white-space:nowrap;">Сортировка:</span>
                    <select id="orderSortSelect" class="form-control" style="width:200px; padding:4px 8px;" onchange="setOrderSort(this.value)">
                        <option value="date_desc">📅 Сначала новые (по дате)</option>
                        <option value="date_asc">📅 Сначала старые (по дате)</option>
                        <option value="id_desc">🔢 Номер заказа (по убыв.)</option>
                        <option value="id_asc">🔢 Номер заказа (по возр.)</option>
                        <option value="price_desc">💰 Сумма (по убыванию)</option>
                        <option value="price_asc">💰 Сумма (по возрастанию)</option>
                        <option value="client_asc">🔤 Клиент (А-Я / A-Z)</option>
                        <option value="client_desc">🔤 Клиент (Я-А / Z-A)</option>
                    </select>
                </div>
            </div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr>
                            <th style="cursor:pointer; user-select:none;" onclick="toggleOrderColSort('id')" title="Сортировать по номеру">
                                № Заказа <span id="sortIcon_id">⬍</span>
                            </th>
                            <th style="cursor:pointer; user-select:none;" onclick="toggleOrderColSort('date')" title="Сортировать по дате">
                                Дата <span id="sortIcon_date">▼</span>
                            </th>
                            <th style="cursor:pointer; user-select:none;" onclick="toggleOrderColSort('client')" title="Сортировать по клиенту">
                                Клиент <span id="sortIcon_client">⬍</span>
                            </th>
                            <th style="cursor:pointer; user-select:none;" onclick="toggleOrderColSort('price')" title="Сортировать по сумме">
                                Сумма <span id="sortIcon_price">⬍</span>
                            </th>
                            <th>Статус</th>
                            <th>Экспортные документы</th>
                            <th>Действия</th>
                        </tr>
                    </thead>
                    <tbody id="ordersTableBody"></tbody>
                </table>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ЗАКУПА -->
    <div class="modal" id="procurementsModal">
        <div class="modal-content" style="max-width: 950px;">
            <div class="modal-header">
                <h2>🌿 Приход товара из теплицы на склад</h2>
                <button class="close-btn" onclick="closeProcurementsModal()">&times;</button>
            </div>
            <div style="margin-bottom:1rem;">
                <button class="btn btn-sm btn-success" onclick="openNewProcurementForm()">+ Новый Акт Сбора / Прихода</button>
            </div>

            <div id="newProcurementSection" style="display:none; background:#f8fafc; padding:1.2rem; border-radius:8px; margin-bottom:1.2rem; border:1px solid #cbd5e1;">
                <h3 style="margin-bottom:0.8rem; color:var(--accent);" id="procFormTitle">Акт прихода роз из теплицы</h3>
                <form onsubmit="handleSaveProcurement(event)">
                    <input type="hidden" id="editingProcId" value="">
                    <div class="form-row">
                        <div class="form-group"><label>Теплица / Блок / Парник</label><input type="text" id="procSupplier" class="form-control" required placeholder="Теплица №1, Раздан"></div>
                        <div class="form-group"><label>№ Документа</label><input type="text" id="procDocNum" class="form-control" required placeholder="ПРХ-101"></div>
                        <div class="form-group"><label>Дата прихода</label><input type="date" id="procDate" class="form-control" required></div>
                    </div>

                    <div style="margin: 1rem 0;">
                        <label style="font-weight:bold; font-size:0.85rem;">Цветы в акте сбора / прихода:</label>
                        <div class="table-responsive">
                            <table>
                                <thead>
                                    <tr><th>Цветок / Сорт со склада</th><th>Размер</th><th style="text-align:center;">Количество (пачек)</th><th style="text-align:center;">Всего штук</th><th>Удалить</th></tr>
                                </thead>
                                <tbody id="procurementItemsTable"></tbody>
                            </table>
                        </div>

                        <div style="margin-top: 0.8rem; display: flex; gap: 8px; flex-wrap: wrap; align-items: flex-end;">
                            <div style="flex:2; min-width:200px;"><select id="procSelectFlower" class="form-control"></select></div>
                            <div style="width:120px;"><input type="number" id="procQtyInput" class="form-control" value="10" placeholder="Пачек"></div>
                            <button type="button" class="btn btn-sm btn-outline" onclick="addProcurementRow()">+ Добавить сорт</button>
                        </div>
                    </div>

                    <div style="display:flex; justify-content:space-between; align-items:center; margin-top:1rem;">
                        <div style="font-size:1.05rem; font-weight:bold;">Всего оприходовано: <span id="procTotalPacksDisplay" style="color:var(--accent);">0</span> пач. (<span id="procTotalPiecesDisplay" style="color:var(--accent);">0</span> шт.)</div>
                        <div style="display:flex; gap:8px;">
                            <button type="submit" class="btn btn-success btn-sm">💾 Оприходовать на склад</button>
                            <button type="button" class="btn btn-dark btn-sm" onclick="closeNewProcurementForm()">Отмена</button>
                        </div>
                    </div>
                </form>
            </div>

            <div class="table-responsive">
                <table>
                    <thead>
                        <tr><th>№ Документа</th><th>Дата прихода</th><th>Теплица / Парник</th><th style="text-align:center;">Пачек</th><th style="text-align:center;">Штук</th><th>Состав поступления</th><th style="text-align:center;">Документ</th><th>Действия</th></tr>
                    </thead>
                    <tbody id="procurementsTableBody"></tbody>
                </table>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО КАССЫ -->
    <div class="modal" id="financeModal">
        <div class="modal-content" style="max-width: 900px;">
            <div class="modal-header">
                <h2>💰 Касса, Расходы и Прибыль (P&L)</h2>
                <button class="close-btn" onclick="closeFinanceModal()">&times;</button>
            </div>
            <div class="fin-cards">
                <div class="fin-card income"><h4>Выручка</h4><div class="num" id="finTotalIncome">0 ֏</div></div>
                <div class="fin-card expense"><h4>Расходы</h4><div class="num" id="finTotalExpense">0 ֏</div></div>
                <div class="fin-card profit"><h4>Чистая Прибыль</h4><div class="num" id="finNetProfit">0 ֏</div></div>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО АНАЛИТИКИ -->
    <div class="modal" id="analyticsModal">
        <div class="modal-content" style="max-width: 900px;">
            <div class="modal-header">
                <h2>📊 Аналитика Продаж и Графики</h2>
                <button class="close-btn" onclick="closeAnalyticsModal()">&times;</button>
            </div>
            <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap:1.5rem; margin-top:1rem;">
                <div style="background:#f8fafc; padding:1rem; border-radius:8px; border:1px solid #e2e8f0;">
                    <h3 style="font-size:0.95rem; margin-bottom:0.8rem; text-align:center;">Продажи по категориям</h3>
                    <canvas id="categoryChart"></canvas>
                </div>
                <div style="background:#f8fafc; padding:1rem; border-radius:8px; border:1px solid #e2e8f0;">
                    <h3 style="font-size:0.95rem; margin-bottom:0.8rem; text-align:center;">Выручка по дням</h3>
                    <canvas id="revenueChart"></canvas>
                </div>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО ДОСТУПОВ -->
    <div class="modal" id="rolesModal">
        <div class="modal-content" style="max-width: 800px;">
            <div class="modal-header">
                <h2>👑 Управление Доступами и Ролями</h2>
                <button class="close-btn" onclick="closeRolesModal()">&times;</button>
            </div>
            <div class="table-responsive">
                <table>
                    <thead>
                        <tr><th>Имя</th><th>Email</th><th>Текущая Роль</th><th>Изменить Доступ</th></tr>
                    </thead>
                    <tbody id="rolesTableBody"></tbody>
                </table>
            </div>
        </div>
    </div>

    <!-- МОДАЛЬНОЕ ОКНО СКЛАДА -->
    <div class="modal" id="adminModal">
        <div class="modal-content" style="max-width: 1150px;">
            <div class="modal-header">
                <h2>📦 Управление Складом и Цветами</h2>
                <button class="close-btn" onclick="closeAdminModal()">&times;</button>
            </div>

            <div style="margin-bottom: 1rem; display:flex; gap:8px; flex-wrap:wrap; justify-content:space-between; align-items:center;">
                <div style="display:flex; gap:8px; align-items:center; flex-wrap:wrap;">
                    <button class="btn btn-sm" onclick="showWarehouseSection('list')">Список Склада</button>
                    <button class="btn btn-outline btn-sm" onclick="showWarehouseSection('add')">+ Добавить новый сорт</button>
                    <button class="btn btn-outline btn-sm" onclick="openBoxSettingsModal()">📦 Параметры коробки</button>
                    
                    <label class="btn btn-success btn-sm" style="margin:0; cursor:pointer;">
                        📥 Загрузить остатки из Excel (.xlsx)
                        <input type="file" id="excelFileInput" accept=".xlsx, .xls, .csv" style="display:none;" onchange="importDailyStock(event)">
                    </label>
                    <button class="btn btn-outline btn-sm" onclick="resetAllPhotosToLocal()" title="Принудительно переключить все картинки в базе на for_crm/">🔄 Привязать фото к for_crm</button>
                </div>
                <button class="btn btn-dark btn-sm" onclick="exportStockExcel()">📊 Выгрузить в Excel (.xlsx)</button>
            </div>

            <div id="warehouseListSection">
                <div class="table-responsive">
                    <table>
                        <thead>
                            <tr>
                                <th>Фото</th><th>Вид</th><th>Название сорта</th><th>Размер</th>
                                <th style="text-align:center;">Штук в пачке</th>
                                <th style="text-align:center;">Вес шт. (г)</th>
                                <th style="text-align:center;">Вес пачки (кг)</th>
                                <th style="text-align:center;">Остаток (Пачки/Կապ)</th>
                                <th style="text-align:center;">Остаток (Штук/Քանակ)</th>
                                <th>Быстрый Приход / Списание</th>
                                <th>Действия</th>
                            </tr>
                        </thead>
                        <tbody id="adminTableBody"></tbody>
                    </table>
                </div>
            </div>

            <div id="warehouseAddSection" style="display:none; background:#f9f9f9; padding:1.2rem; border-radius:8px; border:1px solid #ddd;">
                <h3 style="margin-bottom:1rem; color:var(--primary);" id="flowerFormTitle">Добавить Новый Сорт Роз</h3>
                <form id="addFlowerForm" onsubmit="handleFlowerFormSubmit(event)">
                    <input type="hidden" id="editItemId" value="">
                    <div class="form-row">
                        <div class="form-group">
                            <label>Вид розы</label>
                            <select id="flowerCategory" class="form-control" required onchange="setDefaultPiecesForCategory()">
                                <option value="Одноголовая">🌹 Одноголовая</option>
                                <option value="Кустовая">🌿 Кустовая (Spray)</option>
                                <option value="Эксклюзивная">🌟 Эксклюзивная</option>
                            </select>
                        </div>
                        <div class="form-group" style="flex:2;">
                            <label>Название сорта</label>
                            <input type="text" id="flowerName" class="form-control" required placeholder="Роза Red Naomi">
                        </div>
                    </div>
                    <div class="form-row">
                        <div class="form-group"><label>Размер</label><input type="text" id="flowerSize" class="form-control" required placeholder="60 см"></div>
                        <div class="form-group"><label>Штук в одной пачке</label><input type="number" id="flowerPcsPerPack" class="form-control" required value="15" placeholder="15" oninput="recalcFormWeights()"></div>
                        <div class="form-group"><label>Вес штуки (грамм)</label><input type="number" id="flowerWeightPiece" class="form-control" placeholder="напр. 65 г" step="0.1" oninput="onFormStemWeightInput(this.value)"></div>
                        <div class="form-group"><label>Вес пачки (кг)</label><input type="number" id="flowerWeightPack" class="form-control" placeholder="напр. 0.98 кг" step="0.01" oninput="onFormPackWeightInput(this.value)"></div>
                    </div>
                    <div class="form-row">
                        <div class="form-group"><label>Остаток (пачек)</label><input type="number" id="flowerPacks" class="form-control" required placeholder="10"></div>
                        <div class="form-group"><label>Остаток (шт)</label><input type="number" id="flowerStock" class="form-control" required placeholder="150"></div>
                    </div>
                    <div class="form-group">
                        <label>Ссылка на картинку (URL)</label>
                        <input type="url" id="flowerImage" class="form-control" required placeholder="https://...">
                    </div>
                    <div style="display:flex; gap:8px;">
                        <button type="submit" class="btn btn-success">Сохранить на Склад</button>
                        <button type="button" class="btn btn-dark" onclick="showWarehouseSection('list')">Отмена</button>
                    </div>
                </form>
            </div>
        </div>
    </div>

    <!-- СКРИПТЫ -->
    <script>
        const DEFAULT_FLOWER_IMAGE = 'https://images.unsplash.com/photo-1518709268805-4e9042af9f23?auto=format&fit=crop&w=600&q=80';

        const firebaseConfig = {
            apiKey: "AIzaSyC5pdi-fTgYpXN3nL7Ei4tLbDcTvO1WV5E",
            authDomain: "rosegarden-db.firebaseapp.com",
            databaseURL: "https://rosegarden-db-default-rtdb.europe-west1.firebasedatabase.app",
            projectId: "rosegarden-db",
            storageBucket: "rosegarden-db.firebasestorage.app",
            messagingSenderId: "455411771135",
            appId: "1:455411771135:web:62cdd2d0197835a0f3ceca",
            measurementId: "G-ZP6YZX6CZQ"
        };

        firebase.initializeApp(firebaseConfig);
        const auth = firebase.auth();
        const db = firebase.database();

        let currentUser = null;
        let userRole = 'Blocked';
        let isRegisterMode = false;
        let flowers = [];
        let clients = [];
        let orders = [];
        let procurements = [];
        let currentProcurementItems = [];
        let cart = {};
        let activeOrderItems = [];
        let activeOrderBoxPacking = null;
        let isOrderImportedFromExcel = false;

        try {
            const savedCart = localStorage.getItem('rosegarden_cart');
            if (savedCart) cart = JSON.parse(savedCart);
        } catch (e) { cart = {}; }

        // Мгновенная отрисовка каталога из локального кэша без ожидания сетевого ответа
        try {
            const cachedFlowers = localStorage.getItem('rosegarden_cached_flowers');
            if (cachedFlowers) {
                flowers = JSON.parse(cachedFlowers);
                setTimeout(() => {
                    renderNameFilterChips();
                    renderCatalog();
                    updateCartBar();
                }, 0);
            }
            const cachedClients = localStorage.getItem('rosegarden_cached_clients');
            if (cachedClients) clients = JSON.parse(cachedClients);
            const cachedOrders = localStorage.getItem('rosegarden_cached_orders');
            if (cachedOrders) orders = JSON.parse(cachedOrders);
        } catch (e) {}

        let selectedTypeFilter = 'ALL';
        let selectedSizeFilter = 'ALL';
        let selectedNameFilter = 'ALL';

        db.ref('clients').on('value', (s) => {
            clients = s.val() ? Object.values(s.val()) : [];
            try { localStorage.setItem('rosegarden_cached_clients', JSON.stringify(clients)); } catch(e) {}
            if (document.getElementById('clientsModal').classList.contains('active')) {
                renderClientsTable();
            }
        });

        window.setCardSize = function(size, el) {
            document.querySelectorAll('#cardSizeFilters .size-chip').forEach(c => c.classList.remove('active'));
            el.classList.add('active');
            const root = document.documentElement;
            if (size === 'compact') {
                root.style.setProperty('--card-min-width', '200px');
                root.style.setProperty('--image-height', '160px');
            } else if (size === 'medium') {
                root.style.setProperty('--card-min-width', '260px');
                root.style.setProperty('--image-height', '240px');
            } else if (size === 'large') {
                root.style.setProperty('--card-min-width', '340px');
                root.style.setProperty('--image-height', '320px');
            }
        };

        window.openClientsModal = function() { document.getElementById('clientsModal').classList.add('active'); renderClientsTable(); };
        window.closeClientsModal = function() { document.getElementById('clientsModal').classList.remove('active'); };

        // Постоянная синхронизация заказов для точного подсчета продаж по клиентам
        db.ref('orders').on('value', (s) => {
            orders = s.val() ? Object.values(s.val()) : [];
            try { localStorage.setItem('rosegarden_cached_orders', JSON.stringify(orders)); } catch(e) {}
            if (document.getElementById('ordersModal')?.classList.contains('active')) {
                renderOrdersTable();
            }
            if (document.getElementById('clientsModal')?.classList.contains('active')) {
                renderClientsTable();
            }
            if (document.getElementById('clientSalesModal')?.classList.contains('active') && activeSalesClientId) {
                renderClientSalesData(activeSalesClientId);
            }
        });

        window.openOrdersModal = function() {
            document.getElementById('ordersModal').classList.add('active');
            renderOrdersTable();
        };
        window.closeOrdersModal = function() { document.getElementById('ordersModal').classList.remove('active'); };

        window.exportOrdersExcel = function() {
            if (!orders || orders.length === 0) return alert('Нет заказов!');
            const wb = XLSX.utils.book_new();
            const wsData = [
                ["🌸 РОУЗ ГАРДЕН — ЗАКАЗЫ"],
                ["№ Заказа", "Дата", "Клиент", "Телефон", "Статус", "Состав", "Сумма"]
            ];
            let total = 0;
            orders.forEach(o => {
                total += Number(o.totalPrice || 0);
                let itemsStr = (o.items || []).map(i => `${i.name}: ${i.packs} пач. (${i.price} ${i.currency || '֏'})`).join(' | ');
                wsData.push([o.id, o.date, o.clientName, o.clientPhone, o.status, itemsStr, o.totalPrice]);
            });
            wsData.push([], ["ИТОГО", "", "", "", "", "", total]);
            const ws = XLSX.utils.aoa_to_sheet(wsData);
            XLSX.utils.book_append_sheet(wb, ws, "Заказы");
            XLSX.writeFile(wb, `RoseGarden_Orders_${Date.now()}.xlsx`);
        };

        window.openProcurementsModal = function() {
            document.getElementById('procurementsModal').classList.add('active');
            populateProcurementFlowerSelect();
            db.ref('procurements').on('value', (s) => {
                procurements = s.val() ? Object.values(s.val()) : [];
                renderProcurementsTable();
            });
        };
        window.closeProcurementsModal = function() { document.getElementById('procurementsModal').classList.remove('active'); };

        window.openFinanceModal = function() { document.getElementById('financeModal').classList.add('active'); calculateFinance(); };
        window.closeFinanceModal = function() { document.getElementById('financeModal').classList.remove('active'); };

        window.openAnalyticsModal = function() { document.getElementById('analyticsModal').classList.add('active'); renderCharts(); };
        window.closeAnalyticsModal = function() { document.getElementById('analyticsModal').classList.remove('active'); };

        window.openRolesModal = function() { document.getElementById('rolesModal').classList.add('active'); renderRolesTable(); };
        window.closeRolesModal = function() { document.getElementById('rolesModal').classList.remove('active'); };

        window.openAdminModal = function() { document.getElementById('adminModal').classList.add('active'); renderAdminTable(); };
        window.closeAdminModal = function() { document.getElementById('adminModal').classList.remove('active'); };

        window.showWarehouseSection = function(sec) {
            document.getElementById('warehouseListSection').style.display = sec === 'list' ? 'block' : 'none';
            document.getElementById('warehouseAddSection').style.display = sec === 'add' ? 'block' : 'none';
            if (sec === 'add' && !document.getElementById('editItemId').value) setDefaultPiecesForCategory();
        };

        window.setDefaultPiecesForCategory = function() {
            const cat = document.getElementById('flowerCategory').value;
            const pcsInput = document.getElementById('flowerPcsPerPack');
            if (pcsInput) pcsInput.value = (cat === 'Одноголовая') ? 15 : 10;
        };

        auth.onAuthStateChanged((user) => {
            if (user) {
                currentUser = user;
                db.ref('users/' + user.uid).on('value', (snapshot) => {
                    const userData = snapshot.val();
                    if (userData) {
                        userRole = userData.role || 'Blocked';
                        document.getElementById('currentUserInfo').innerHTML = `👤 ${userData.name || user.email} (${getRoleBadge(userRole)})`;
                        applyRolePermissions();
                    } else {
                        const isAdmin = user.email.includes('admin') || user.email === 'mgtir11@gmail.com';
                        userRole = isAdmin ? 'Admin' : 'Blocked';
                        db.ref('users/' + user.uid).set({ email: user.email, name: user.email.split('@')[0], role: userRole });
                    }
                    document.getElementById('authOverlay').style.display = 'none';
                });
            } else {
                currentUser = null;
                document.getElementById('authOverlay').style.display = 'flex';
            }
        });

        function applyRolePermissions() {
            document.querySelectorAll('.admin-only').forEach(el => el.style.display = userRole === 'Admin' ? 'inline-flex' : 'none');
        }

        function getRoleBadge(role) {
            if (role === 'Admin') return '<span class="role-badge role-admin">Админ</span>';
            if (role === 'Manager') return '<span class="role-badge role-manager">Менеджер</span>';
            return '<span class="role-badge role-blocked">Заблокирован</span>';
        }

        window.toggleAuthMode = function() {
            isRegisterMode = !isRegisterMode;
            document.getElementById('authTitle').innerText = isRegisterMode ? 'Регистрация' : 'Вход в CRM';
            document.getElementById('authSubmitBtn').innerText = isRegisterMode ? 'Зарегистрироваться' : 'Войти';
            document.getElementById('authToggleText').innerText = isRegisterMode ? 'Уже есть аккаунт?' : 'Нет аккаунта?';
            document.getElementById('authToggleBtn').innerText = isRegisterMode ? 'Войти' : 'Зарегистрироваться';
            document.getElementById('authNameGroup').style.display = isRegisterMode ? 'block' : 'none';
        };

        window.handleAuthSubmit = function(e) {
            e.preventDefault();
            const email = document.getElementById('authEmail').value;
            const password = document.getElementById('authPassword').value;
            const name = document.getElementById('authName').value;

            if (isRegisterMode) {
                auth.createUserWithEmailAndPassword(email, password).then((cred) => {
                    const isAdmin = email.includes('admin') || email === 'mgtir11@gmail.com';
                    db.ref('users/' + cred.user.uid).set({ email, name: name || email.split('@')[0], role: isAdmin ? 'Admin' : 'Blocked' });
                    alert('Успешно!');
                }).catch(err => alert(err.message));
            } else {
                auth.signInWithEmailAndPassword(email, password).catch(err => alert('Ошибка: ' + err.message));
            }
        };

        window.handleLogout = function() { auth.signOut(); };

        window.exportStockExcel = function() {
            if (!flowers || flowers.length === 0) return alert('Пусто!');
            const wb = XLSX.utils.book_new();
            const wsData = [
                ["🌸 РОУЗ ГАРДЕН — ОСТАТКИ"],
                ["№", "Вид", "Сорт", "Размер", "Штук/пач", "Пачки", "Штук"]
            ];
            let tPacks = 0, tQty = 0;
            flowers.forEach((f, idx) => {
                tPacks += Number(f.packs || 0);
                tQty += Number(f.stock || 0);
                wsData.push([idx+1, f.category, f.name, f.size, f.pcsPerPack || 15, f.packs || 0, f.stock || 0]);
            });
            wsData.push([], ["ИТОГО", "", "", "", tPacks, tQty]);
            const ws = XLSX.utils.aoa_to_sheet(wsData);
            XLSX.utils.book_append_sheet(wb, ws, "Склад");
            XLSX.writeFile(wb, `RoseGarden_Stock_${Date.now()}.xlsx`);
        };

        window.importDailyStock = function(e) {
            const file = e.target.files[0];
            if (!file) return;
            const reader = new FileReader();
            reader.onload = function(evt) {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });
                    const firstSheet = workbook.Sheets[workbook.SheetNames[0]];
                    const rows = XLSX.utils.sheet_to_json(firstSheet, { header: 1, defval: "" });
                    if (rows.length === 0) return alert('Пустой файл!');

                    const sizeColumns = [
                        { stockColIdx: 1, packColIdx: 2, size: '30 см' },
                        { stockColIdx: 3, packColIdx: 4, size: '40 см' },
                        { stockColIdx: 5, packColIdx: 6, size: '50 см' },
                        { stockColIdx: 7, packColIdx: 8, size: '60 см' },
                        { stockColIdx: 9, packColIdx: 10, size: '70 см' },
                        { stockColIdx: 11, packColIdx: 12, size: '80 см' },
                        { stockColIdx: 13, packColIdx: 14, size: '90 см' },
                        { stockColIdx: 15, packColIdx: 16, size: '100 см' }
                    ];

                    for (let i = 6; i < rows.length; i++) {
                        const row = rows[i];
                        const flowerName = row[0] ? String(row[0]).trim() : '';
                        if (!flowerName || flowerName.includes('Итого') || flowerName.includes('Itogo')) continue;

                        sizeColumns.forEach(item => {
                            if (item.packColIdx >= row.length) return;

                            let pcsVal = parseInt(row[item.stockColIdx], 10) || 0;
                            let packsVal = parseInt(row[item.packColIdx], 10) || 0;
                            
                            let existingByExact = flowers.find(f => f.name.toLowerCase() === flowerName.toLowerCase() && f.size === item.size);
                            let existingAnySize = flowers.find(f => f.name.toLowerCase() === flowerName.toLowerCase());

                            if (existingByExact) {
                                existingByExact.stock = pcsVal;
                                existingByExact.packs = packsVal;
                            } else if (pcsVal > 0 || packsVal > 0) {
                                let category = existingAnySize ? existingAnySize.category : 'Одноголовая';
                                let image = `for_crm/${flowerName}.jpg`;

                                flowers.push({
                                    id: 'FLW-' + Date.now() + '-' + Math.random().toString(36).substring(2, 9),
                                    name: flowerName, 
                                    category: category, 
                                    size: item.size,
                                    pcsPerPack: 15, 
                                    stock: pcsVal, 
                                    packs: packsVal, 
                                    image: image
                                });
                            }
                        });
                    }
                    db.ref('inventory').set(flowers);
                    alert('Остатки успешно импортированы!');
                } catch(err) { alert('Ошибка: ' + err.message); }
            };
            reader.readAsArrayBuffer(file);
        };

        db.ref('inventory').on('value', (snapshot) => {
            const data = snapshot.val();
            flowers = data ? (Array.isArray(data) ? data.filter(Boolean) : Object.values(data)) : [];
            healDuplicateIds(flowers);
            try { localStorage.setItem('rosegarden_cached_flowers', JSON.stringify(flowers)); } catch(e) {}
            renderNameFilterChips();
            renderCatalog();
            renderAdminTable();
            populateProcurementFlowerSelect();
            populateEditOrderFlowerSelect();
            updateCartBar();
        });

        function renderNameFilterChips() {
            const container = document.getElementById('nameFilterChips');
            if (!container) return;
            let available = selectedTypeFilter === 'ALL' ? flowers : flowers.filter(f => f.category === selectedTypeFilter);
            let uniqueNames = [...new Set(available.map(f => f.name))].sort();
            container.innerHTML = `<span class="size-chip ${selectedNameFilter === 'ALL' ? 'active' : ''}" onclick="filterName('ALL', this)">Все сорта</span>`;
            uniqueNames.forEach(name => {
                container.innerHTML += `<span class="size-chip ${selectedNameFilter === name ? 'active' : ''}" onclick="filterName('${name}', this)">${name}</span>`;
            });
        }

        window.filterType = function(type, el) {
            selectedTypeFilter = type;
            document.querySelectorAll('#typeFilters .size-chip').forEach(c => c.classList.remove('active'));
            el.classList.add('active');
            renderNameFilterChips();
            renderCatalog();
        };

        window.filterName = function(name, el) {
            selectedNameFilter = name;
            document.querySelectorAll('#nameFilterChips .size-chip').forEach(c => c.classList.remove('active'));
            el.classList.add('active');
            renderCatalog();
        };

        window.filterSize = function(size, el) {
            selectedSizeFilter = size;
            document.querySelectorAll('#sizeFilters .size-chip').forEach(c => c.classList.remove('active'));
            el.classList.add('active');
            renderCatalog();
        };

                function getFlowerPhotoUrl(flower) {
            const cleanName = (flower.name || '').trim();
            // Всегда отдаем приоритет локальной папке for_crm по названию сорта
            if (cleanName) {
                return `for_crm/${cleanName}.jpg`;
            }
            if (flower.image && (flower.image.startsWith('for_crm/') || flower.image.startsWith('for crm/'))) {
                return flower.image;
            }
            return flower.image || DEFAULT_FLOWER_IMAGE;
        }

        function handleFlowerImgError(img) {
            const name = (img.dataset.name || '').trim();
            const orig = img.dataset.orig || '';
            const step = parseInt(img.dataset.step || '0', 10);

            if (step === 0) {
                img.dataset.step = '1';
                img.src = `for_crm/${name}.png`;
            } else if (step === 1) {
                img.dataset.step = '2';
                img.src = `for_crm/${name}.JPG`;
            } else if (step === 2) {
                img.dataset.step = '3';
                img.src = `for crm/${name}.jpg`;
            } else if (step === 3) {
                img.dataset.step = '4';
                img.src = `for crm/${name}.png`;
            } else if (step === 4 && orig && orig.startsWith('http')) {
                img.dataset.step = '5';
                img.src = orig;
            } else {
                img.onerror = null;
                img.src = DEFAULT_FLOWER_IMAGE;
            }
        }

        window.resetAllPhotosToLocal = function() {
            if (!flowers || flowers.length === 0) return alert('Список цветов на складе пуст!');
            if (!confirm('Переписать ссылки на фото в базе для всех сортов роз на папку for_crm/?')) return;
            flowers.forEach(f => {
                const clean = (f.name || '').trim();
                f.image = `for_crm/${clean}.jpg`;
            });
            db.ref('inventory').set(flowers).then(() => {
                alert('Все фото в базе данных успешно переключены на for_crm/!');
                renderCatalog();
                renderAdminTable();
            }).catch(err => alert('Ошибка обновления: ' + err.message));
        };

        function renderCatalog() {
            const grid = document.getElementById('catalogGrid');
            const search = document.getElementById('searchInput').value.toLowerCase();
            grid.innerHTML = '';
            flowers.filter(f => {
                return (f.name.toLowerCase().includes(search)) &&
                       (selectedTypeFilter === 'ALL' || f.category === selectedTypeFilter) &&
                       (selectedSizeFilter === 'ALL' || f.size.includes(selectedSizeFilter)) &&
                       (selectedNameFilter === 'ALL' || f.name === selectedNameFilter);
            }).forEach(f => {
                const photoUrl = getFlowerPhotoUrl(f);
                const cleanName = (f.name || '').trim();
                grid.innerHTML += `
                    <div class="card">
                        <div class="image-wrapper">
                            <img src="${photoUrl}" alt="${f.name}" loading="lazy" decoding="async" data-name="${f.name}" data-orig="${f.image || ''}" onerror="handleFlowerImgError(this)">
                            <div class="size-tag">${f.size}</div>
                            <div class="category-tag">${f.category || 'Одноголовая'}</div>
                        </div>
                        <div class="card-body">
                            <h3 class="card-title">${f.name}</h3>
                            <p style="margin-bottom:0.25rem; font-size:0.90rem;">Остаток: <strong>${f.packs || 0} пач (${f.stock || 0} шт)</strong></p>
                            ${(f.weightPiece || f.weightPack) ? `<p style="margin-bottom:0.45rem; font-size:0.80rem; color:#64748b;">⚖️ Вес: <strong>${f.weightPiece ? f.weightPiece + ' г/шт' : ''}</strong> ${f.weightPack ? '(' + f.weightPack + ' кг/пач)' : ''}</p>` : ''}
                            <div class="card-footer-action">
                                <div class="cart-input-box">
                                    <button class="btn btn-outline btn-sm" onclick="adjustCardQty('${f.id}', -1)">-</button>
                                    <input type="number" id="cardQty_${f.id}" class="cart-qty-input" value="1">
                                    <button class="btn btn-outline btn-sm" onclick="adjustCardQty('${f.id}', 1)">+</button>
                                    <button class="btn btn-success btn-sm" style="flex:1;" onclick="addToCartDirect('${f.id}')">🛒 В корзину</button>
                                </div>
                            </div>
                        </div>
                    </div>
                `;
            });
        }

        window.adjustCardQty = function(id, delta) {
            const input = document.getElementById(`cardQty_${id}`);
            if (input) input.value = Math.max(1, (parseInt(input.value, 10) || 0) + delta);
        };

        window.addToCartDirect = function(id) {
            const flower = flowers.find(f => f.id === id);
            if (!flower) return;
            const packs = parseInt(document.getElementById(`cardQty_${id}`).value, 10) || 1;
            if (!cart[id]) cart[id] = { flowerId: flower.id, packs: 0 };
            cart[id].packs += packs;
            localStorage.setItem('rosegarden_cart', JSON.stringify(cart));
            updateCartBar();
        };

        function updateCartBar() {
            const bar = document.getElementById('cartBar');
            const items = Object.values(cart);
            if (items.length === 0) { bar.style.display = 'none'; return; }
            bar.style.display = 'flex';
            let tPacks = 0;
            items.forEach(i => { tPacks += i.packs; });
            document.getElementById('cartCount').innerText = tPacks;
        }

        window.clearCart = function() { cart = {}; localStorage.removeItem('rosegarden_cart'); updateCartBar(); };

        function populateEditOrderFlowerSelect() {
            const sel = document.getElementById('editAddFlowerSelect');
            if (!sel) return;
            sel.innerHTML = '<option value="">-- Добавить сорт --</option>';
            flowers.forEach(f => sel.innerHTML += `<option value="${f.id}">${f.name} (${f.size})</option>`);
        }

        window.openSaveOrderModal = function() {
            if (Object.keys(cart).length === 0) return alert('Корзина пуста!');
            document.getElementById('saveOrderModal').classList.add('active');
            document.getElementById('orderModalTitle').innerText = '💾 Оформление Продажи';
            document.getElementById('editingOrderId').value = '';
            document.getElementById('orderTotalBoxesInput').value = '';
            activeOrderBoxPacking = null;
            isOrderImportedFromExcel = false;
            
            activeOrderItems = Object.values(cart).map(i => {
                let f = flowers.find(fl => fl.id === i.flowerId);
                return {
                    flowerId: i.flowerId,
                    name: f ? f.name : 'Цветок',
                    category: f ? (f.category || 'Одноголовая') : 'Одноголовая',
                    size: f ? f.size : '60 см',
                    pcsPerPack: f ? (f.pcsPerPack || 15) : 15,
                    packs: i.packs,
                    price: 0,
                    currency: 'AMD'
                };
            });
            loadClientsIntoSelect('');
            applyClientPricesToActiveOrder();
            renderCheckoutItemsTable();
        };
        window.closeSaveOrderModal = function() { document.getElementById('saveOrderModal').classList.remove('active'); };

        function loadClientsIntoSelect(selectedId) {
            const sel = document.getElementById('orderClientSelect');
            sel.innerHTML = '<option value="">-- Выберите клиента --</option>';
            clients.forEach(c => sel.innerHTML += `<option value="${c.id}" ${c.id === selectedId ? 'selected' : ''}>${c.name} (${c.phone})</option>`);
        }

        window.onClientSelectChanged = function() {
            applyClientPricesToActiveOrder();
            renderCheckoutItemsTable();
        };

        function applyClientPricesToActiveOrder() {
            const clientId = document.getElementById('orderClientSelect').value;
            const client = clients.find(c => c.id === clientId);
            
            activeOrderItems.forEach(item => {
                let f = flowers.find(fl => fl.id === item.flowerId);
                let cat = f ? f.category : item.category;
                let size = f ? f.size : item.size;
                if (client && client.forceTenPcs) {
                    item.pcsPerPack = 10;
                } else {
                    item.pcsPerPack = f ? (f.pcsPerPack || (cat === 'Одноголовая' ? 15 : 10)) : (cat === 'Одноголовая' ? 15 : 10);
                }
                let key = `${cat}_${size}`.replace(/\s+/g, '_');

                if (client && client.customPrices && client.customPrices[key]) {
                    let cp = client.customPrices[key];
                    if (cp.currency === 'EUR' && Number(cp.eurPrice) > 0) {
                        item.price = Number(cp.eurPrice);
                        item.currency = 'EUR';
                    } else if (cp.currency === 'USD' && Number(cp.usdPrice) > 0) {
                        item.price = Number(cp.usdPrice);
                        item.currency = 'USD';
                    } else if (Number(cp.amdPrice) > 0) {
                        item.price = Number(cp.amdPrice);
                        item.currency = 'AMD';
                    } else if (Number(cp.usdPrice) > 0) {
                        item.price = Number(cp.usdPrice);
                        item.currency = 'USD';
                    } else if (Number(cp.eurPrice) > 0) {
                        item.price = Number(cp.eurPrice);
                        item.currency = 'EUR';
                    }
                } else {
                    item.price = 0;
                    item.currency = 'AMD';
                }
            });
        }

        function renderCheckoutItemsTable() {
            const tbody = document.getElementById('checkoutItemsTableBody');
            tbody.innerHTML = '';
            let sumTotalAmd = 0;
            let sumTotalUsd = 0;
            let sumTotalEur = 0;
            let hasUsd = false;
            let hasAmd = false;
            let hasEur = false;

            activeOrderItems.forEach((item, idx) => {
                let totalPieces = item.packs * (item.pcsPerPack || 15);
                let s = item.currency === 'AMD' ? (item.packs * item.price) : (totalPieces * item.price);
                if (item.currency === 'EUR') {
                    sumTotalEur += s;
                    hasEur = true;
                } else if (item.currency === 'USD') {
                    sumTotalUsd += s;
                    hasUsd = true;
                } else {
                    sumTotalAmd += s;
                    hasAmd = true;
                }

                tbody.innerHTML += `
                    <tr>
                        <td><strong>${item.name} (${item.size})</strong></td>
                        <td>
                            <select class="form-control" style="padding:2px; width:80px;" onchange="activeOrderItems[${idx}].currency=this.value; applyClientPricesToActiveOrder(); renderCheckoutItemsTable();">
                                <option value="AMD" ${item.currency==='AMD'?'selected':''}>AMD (֏)</option>
                                <option value="USD" ${item.currency==='USD'?'selected':''}>USD ($)</option>
                                <option value="EUR" ${item.currency==='EUR'?'selected':''}>EUR (€)</option>
                            </select>
                        </td>
                        <td><input type="number" class="form-control" style="width:90px; padding:2px;" value="${item.price}" onchange="activeOrderItems[${idx}].price=Number(this.value); renderCheckoutItemsTable();"></td>
                        <td><input type="number" class="form-control" style="width:70px; padding:2px;" value="${item.packs}" onchange="activeOrderItems[${idx}].packs=Math.max(1,parseInt(this.value)||1); renderCheckoutItemsTable();"></td>
                        <td><strong>${s.toLocaleString()} ${item.currency === 'USD' ? '$' : (item.currency === 'EUR' ? '€' : '֏')}</strong></td>
                        <td><button type="button" class="btn btn-dark btn-sm" onclick="activeOrderItems.splice(${idx},1); renderCheckoutItemsTable();">🗑️</button></td>
                    </tr>
                `;
            });

            let totalStr = '';
            if (hasAmd) totalStr += `${sumTotalAmd.toLocaleString()} ֏ `;
            if (hasUsd) totalStr += `${hasAmd ? '+ ' : ''}${sumTotalUsd.toLocaleString()} $ `;
            if (hasEur) totalStr += `${(hasAmd || hasUsd) ? '+ ' : ''}${sumTotalEur.toLocaleString()} €`;
            document.getElementById('checkoutTotalSum').innerText = totalStr || '0';
        }

        window.addFlowerToEditingOrder = function() {
            const fId = document.getElementById('editAddFlowerSelect').value;
            const packs = parseInt(document.getElementById('editAddPacksInput').value, 10) || 1;
            if (!fId) return;
            const f = flowers.find(fl => fl.id === fId);
            if (!f) return;
            
            activeOrderItems.push({ 
                flowerId: f.id, 
                name: f.name, 
                category: f.category || 'Одноголовая', 
                size: f.size,
                pcsPerPack: f.pcsPerPack || 15, 
                packs, 
                price: 0,
                currency: 'AMD'
            });
            applyClientPricesToActiveOrder();
            renderCheckoutItemsTable();
        };

        window.handleCheckoutSubmit = function(e) {
            e.preventDefault();
            const clientId = document.getElementById('orderClientSelect').value;
            if (!clientId) return alert('Выберите клиента!');
            const client = clients.find(c => c.id === clientId);
            const editingId = document.getElementById('editingOrderId').value;
            const orderId = editingId || 'ORD-' + Date.now().toString().slice(-6);

            let totalPriceCalc = activeOrderItems.reduce((acc, i) => {
                const pcs = i.pcsPerPack || 15;
                const cost = i.currency === 'AMD' ? (i.packs * i.price) : (i.packs * pcs * i.price);
                return acc + cost;
            }, 0);
            
            const boxesInputVal = parseInt(document.getElementById('orderTotalBoxesInput')?.value, 10) || 0;
            const orderPayload = {
                id: orderId, 
                clientId: client.id, 
                clientName: client.name, 
                clientPhone: client.phone || '',
                date: new Date().toLocaleDateString('ru-RU'), 
                totalPrice: totalPriceCalc, 
                status: document.getElementById('orderStatusSelect').value, 
                items: activeOrderItems
            };
            if (boxesInputVal > 0) orderPayload.totalBoxes = boxesInputVal;
            if (activeOrderBoxPacking && activeOrderBoxPacking.length > 0) orderPayload.boxPacking = activeOrderBoxPacking;

            db.ref('orders/' + orderId).set(orderPayload);

            if (!editingId && !isOrderImportedFromExcel) clearCart();
            isOrderImportedFromExcel = false;
            activeOrderBoxPacking = null;
            closeSaveOrderModal();
            alert('Сохранено!');
        };

        window.editOrder = function(id) {
            const order = orders.find(o => o.id === id);
            if (!order) return;
            document.getElementById('saveOrderModal').classList.add('active');
            document.getElementById('orderModalTitle').innerText = '✏️ Редактирование ' + order.id;
            document.getElementById('editingOrderId').value = order.id;
            document.getElementById('orderStatusSelect').value = order.status || 'Новый';
            document.getElementById('orderTotalBoxesInput').value = order.totalBoxes || '';
            activeOrderBoxPacking = order.boxPacking ? JSON.parse(JSON.stringify(order.boxPacking)) : null;
            isOrderImportedFromExcel = false;
            loadClientsIntoSelect(order.clientId);
            activeOrderItems = JSON.parse(JSON.stringify(order.items || []));
            renderCheckoutItemsTable();
        };

        window.openClientPricesModal = function(clientId) {
            const client = clients.find(c => c.id === clientId);
            if (!client) return;
            document.getElementById('pricingClientId').value = client.id;
            document.getElementById('pricingClientName').innerText = client.name;

            let combinations = [
                { category: 'Одноголовая', size: '30 см' },
                { category: 'Одноголовая', size: '40 см' },
                { category: 'Одноголовая', size: '50 см' },
                { category: 'Одноголовая', size: '60 см' },
                { category: 'Одноголовая', size: '70 см' },
                { category: 'Одноголовая', size: '80 см' },
                { category: 'Одноголовая', size: '90 см' },
                { category: 'Одноголовая', size: '100 см' },
                { category: 'Кустовая', size: '50 см' },
                { category: 'Кустовая', size: '60 см' },
                { category: 'Кустовая', size: '70 см' },
                { category: 'Эксклюзивная', size: '60 см' },
                { category: 'Эксклюзивная', size: '70 см' }
            ];

            flowers.forEach(f => {
                if (!combinations.some(c => c.category === f.category && c.size === f.size)) {
                    combinations.push({ category: f.category || 'Одноголовая', size: f.size || '60 см' });
                }
            });

            const tbody = document.getElementById('clientPricesTableBody');
            tbody.innerHTML = '';

            combinations.forEach(comb => {
                let key = `${comb.category}_${comb.size}`.replace(/\s+/g, '_');
                let savedAmd = '';
                let savedUsd = '';
                let savedEur = '';
                let savedCurr = 'AMD';

                if (client.customPrices && client.customPrices[key]) {
                    savedAmd = client.customPrices[key].amdPrice || '';
                    savedUsd = client.customPrices[key].usdPrice || '';
                    savedEur = client.customPrices[key].eurPrice || '';
                    savedCurr = client.customPrices[key].currency || 'AMD';
                }

                tbody.innerHTML += `
                    <tr data-key="${key}" data-cat="${comb.category}" data-size="${comb.size}">
                        <td><strong>${comb.category}</strong> (${comb.size})</td>
                        <td><input type="number" class="form-control price-amd" value="${savedAmd}" placeholder="Цена AMD"></td>
                        <td><input type="number" class="form-control price-usd" value="${savedUsd}" placeholder="Цена USD"></td>
                        <td><input type="number" class="form-control price-eur" value="${savedEur}" placeholder="Цена EUR"></td>
                        <td>
                            <select class="form-control price-curr" style="width:90px;">
                                <option value="AMD" ${savedCurr==='AMD'?'selected':''}>AMD</option>
                                <option value="USD" ${savedCurr==='USD'?'selected':''}>USD</option>
                                <option value="EUR" ${savedCurr==='EUR'?'selected':''}>EUR</option>
                            </select>
                        </td>
                    </tr>
                `;
            });

            document.getElementById('clientPricesModal').classList.add('active');
        };

        window.closeClientPricesModal = function() {
            document.getElementById('clientPricesModal').classList.remove('active');
        };

        window.saveClientPrices = function() {
            const clientId = document.getElementById('pricingClientId').value;
            const rows = document.querySelectorAll('#clientPricesTableBody tr');
            let customPrices = {};

            rows.forEach(row => {
                let key = row.getAttribute('data-key');
                let amdPrice = row.querySelector('.price-amd').value;
                let usdPrice = row.querySelector('.price-usd').value;
                let eurPrice = row.querySelector('.price-eur').value;
                let currency = row.querySelector('.price-curr').value;

                if (amdPrice || usdPrice || eurPrice) {
                    customPrices[key] = {
                        amdPrice: amdPrice ? Number(amdPrice) : 0,
                        usdPrice: usdPrice ? Number(usdPrice) : 0,
                        eurPrice: eurPrice ? Number(eurPrice) : 0,
                        currency: currency
                    };
                }
            });

            db.ref('clients/' + clientId + '/customPrices').set(customPrices).then(() => {
                alert('Персональные цены успешно сохранены!');
                closeClientPricesModal();
            }).catch(err => {
                alert('Ошибка: ' + err.message);
            });
        };

        // Стандартный английский инвойс (с ручным номером и датой)
        window.printOrderInvoice = function(id) {
            const order = orders.find(o => o.id === id);
            if (!order) return;

            const client = clients.find(c => c.id === order.clientId);

            document.getElementById('customInvNumber').value = order.id;
            document.getElementById('customInvDate').value = order.date;
            const setClientField = (valId, val) => {
                const cleanVal = (val || '').trim();
                const valEl = document.getElementById(valId);
                if (valEl) {
                    valEl.innerText = cleanVal || '---';
                    checkEmptyPrint(valEl);
                }
            };
            
            const nameEl = document.getElementById('invClientName');
            if (nameEl) {
                nameEl.innerText = order.clientName || '---';
                checkEmptyPrint(nameEl);
            }
            
            setClientField('invClientReg', client ? client.regNo : '');
            setClientField('invClientLicense', client ? client.license : '');
            setClientField('invClientDcci', client ? client.dcci : '');
            setClientField('invClientAddress', client ? client.address : '');
            
            let totalAmountUsd = 0;
            let totalAmountAmd = 0;
            let totalAmountEur = 0;
            let totalUnits = 0;
            let totalBoxes = Number(order.totalBoxes) > 0 ? Number(order.totalBoxes) : order.items.length;

            const tbody = document.getElementById('invItemsTableBody');
            tbody.innerHTML = '';
            
            order.items.forEach((item, idx) => {
                const f = flowers.find(fl => fl.id === item.flowerId) || flowers.find(fl => fl.name === item.name);
                const pcsPerPack = (client && client.forceTenPcs) ? 10 : (item.pcsPerPack || (f ? f.pcsPerPack : 15) || 15);
                
                let totalPieces = item.packs * pcsPerPack;
                totalUnits += totalPieces;

                let cat = f ? f.category : (item.category || 'Одноголовая');
                let size = f ? f.size : (item.size || '60 см');
                let key = `${cat}_${size}`.replace(/\s+/g, '_');

                let pricePerPcs = item.price || 0;
                let currency = item.currency || 'AMD';

                if (client && client.customPrices && client.customPrices[key]) {
                    let cp = client.customPrices[key];
                    if (cp.currency === 'EUR' && Number(cp.eurPrice) > 0) {
                        pricePerPcs = Number(cp.eurPrice);
                        currency = 'EUR';
                    } else if (cp.currency === 'USD' && Number(cp.usdPrice) > 0) {
                        pricePerPcs = Number(cp.usdPrice);
                        currency = 'USD';
                    } else if (Number(cp.amdPrice) > 0) {
                        pricePerPcs = Number(cp.amdPrice);
                        currency = 'AMD';
                    } else if (Number(cp.usdPrice) > 0) {
                        pricePerPcs = Number(cp.usdPrice);
                        currency = 'USD';
                    } else if (Number(cp.eurPrice) > 0) {
                        pricePerPcs = Number(cp.eurPrice);
                        currency = 'EUR';
                    }
                }

                let sum = currency === 'AMD' ? (item.packs * pricePerPcs) : (totalPieces * pricePerPcs);
                if (currency === 'EUR') {
                    totalAmountEur += sum;
                } else if (currency === 'USD') {
                    totalAmountUsd += sum;
                } else {
                    totalAmountAmd += sum;
                }

                let sizeNum = size ? size.replace(/[^0-9]/g, '') : '60';
                let formattedPrice = `${currency === 'USD' ? '$' : (currency === 'EUR' ? '€' : '')}${Number(pricePerPcs).toFixed(2).replace('.', ',')}`;
                let formattedSum = `${currency === 'USD' ? '$' : (currency === 'EUR' ? '€' : '')}${Number(sum).toFixed(2).replace('.', ',')}`;

                let cleanVariety = (item.name || '').replace(/^Роза\s+/i, '');
                tbody.innerHTML += `
                    <tr>
                        <td style="border:1px solid #333; padding:5px 8px;">${cleanVariety}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:center;">${sizeNum}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:center;">${totalPieces}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:right;">${formattedPrice}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:right;">${formattedSum}</td>
                    </tr>
                `;
            });

            let mainCurrencySymbol = totalAmountEur > 0 ? '€' : (totalAmountUsd > 0 ? '$' : '֏');
            let mainTotalValue = totalAmountEur > 0 ? totalAmountEur : (totalAmountUsd > 0 ? totalAmountUsd : totalAmountAmd);

            document.getElementById('invTopAmountUsd').innerText = `${mainCurrencySymbol}${Number(mainTotalValue).toFixed(2).replace('.', ',')}`;
            document.getElementById('invTopTotalUnits').innerText = totalUnits;
            document.getElementById('inputBoxes').value = totalBoxes;

            // Автоматический точный расчет веса Нетто и Брутто по сортам заказа
            let autoNetoKg = 0;
            order.items.forEach(item => {
                const fl = flowers.find(f => f.id === item.flowerId) || flowers.find(f => f.name === item.name);
                const pcs = item.pcsPerPack || (fl ? fl.pcsPerPack : 15) || 15;
                const packs = Number(item.packs || 0);
                if (fl && fl.weightPack && Number(fl.weightPack) > 0) {
                    autoNetoKg += packs * Number(fl.weightPack);
                } else if (fl && fl.weightPiece && Number(fl.weightPiece) > 0) {
                    autoNetoKg += (packs * pcs * Number(fl.weightPiece)) / 1000;
                }
            });
            if (autoNetoKg > 0) {
                const boxTare = Number(currentBoxSettings.weightKg || 2.8);
                const autoBrutoKg = autoNetoKg + (totalBoxes * boxTare); // + тара коробок из настроек
                document.getElementById('inputNeto').value = Number(autoNetoKg.toFixed(2)).toLocaleString('ru-RU');
                document.getElementById('inputBruto').value = Number(autoBrutoKg.toFixed(2)).toLocaleString('ru-RU');
            }

            document.getElementById('printInvoiceModal').classList.add('active');
        };
        window.closePrintModal = function() { document.getElementById('printInvoiceModal').classList.remove('active'); };

        // Русский инвойс для СТ-1
        window.printSt1Invoice = function(id) {
            const order = orders.find(o => o.id === id);
            if (!order) return;

            const client = clients.find(c => c.id === order.clientId);

            document.getElementById('st1InvOrderId').innerText = order.id;
            document.getElementById('st1InvOrderDate').innerText = order.date;
            const setSt1ClientField = (valId, val) => {
                const cleanVal = (val || '').trim();
                const valEl = document.getElementById(valId);
                if (valEl) {
                    valEl.innerText = cleanVal || '---';
                    checkEmptyPrint(valEl);
                }
            };
            
            const st1NameEl = document.getElementById('st1InvClientName');
            if (st1NameEl) {
                st1NameEl.innerText = order.clientName || '---';
                checkEmptyPrint(st1NameEl);
            }
            
            setSt1ClientField('st1InvClientReg', client ? client.regNo : '');
            setSt1ClientField('st1InvClientLicense', client ? client.license : '');
            setSt1ClientField('st1InvClientDcci', client ? client.dcci : '');
            setSt1ClientField('st1InvClientAddress', client ? client.address : '');
            
            let totalAmountUsd = 0;
            let totalAmountAmd = 0;
            let totalAmountEur = 0;
            let totalUnits = 0;
            let totalBoxes = Number(order.totalBoxes) > 0 ? Number(order.totalBoxes) : order.items.length;

            const tbody = document.getElementById('st1InvItemsTableBody');
            tbody.innerHTML = '';
            
            order.items.forEach((item, idx) => {
                const f = flowers.find(fl => fl.id === item.flowerId) || flowers.find(fl => fl.name === item.name);
                const pcsPerPack = (client && client.forceTenPcs) ? 10 : (item.pcsPerPack || (f ? f.pcsPerPack : 15) || 15);
                
                let totalPieces = item.packs * pcsPerPack;
                totalUnits += totalPieces;

                let cat = f ? f.category : (item.category || 'Одноголовая');
                let size = f ? f.size : (item.size || '60 см');
                let key = `${cat}_${size}`.replace(/\s+/g, '_');

                let pricePerPcs = item.price || 0;
                let currency = item.currency || 'AMD';

                if (client && client.customPrices && client.customPrices[key]) {
                    let cp = client.customPrices[key];
                    if (cp.currency === 'EUR' && Number(cp.eurPrice) > 0) {
                        pricePerPcs = Number(cp.eurPrice);
                        currency = 'EUR';
                    } else if (cp.currency === 'USD' && Number(cp.usdPrice) > 0) {
                        pricePerPcs = Number(cp.usdPrice);
                        currency = 'USD';
                    } else if (Number(cp.amdPrice) > 0) {
                        pricePerPcs = Number(cp.amdPrice);
                        currency = 'AMD';
                    } else if (Number(cp.usdPrice) > 0) {
                        pricePerPcs = Number(cp.usdPrice);
                        currency = 'USD';
                    } else if (Number(cp.eurPrice) > 0) {
                        pricePerPcs = Number(cp.eurPrice);
                        currency = 'EUR';
                    }
                }

                let sum = currency === 'AMD' ? (item.packs * pricePerPcs) : (totalPieces * pricePerPcs);
                if (currency === 'EUR') {
                    totalAmountEur += sum;
                } else if (currency === 'USD') {
                    totalAmountUsd += sum;
                } else {
                    totalAmountAmd += sum;
                }

                let sizeNum = size ? size.replace(/[^0-9]/g, '') : '60';
                let formattedPrice = `${currency === 'USD' ? '$' : (currency === 'EUR' ? '€' : '')}${Number(pricePerPcs).toFixed(2).replace('.', ',')}`;
                let formattedSum = `${currency === 'USD' ? '$' : (currency === 'EUR' ? '€' : '')}${Number(sum).toFixed(2).replace('.', ',')}`;

                let cleanVariety = (item.name || '').replace(/^Роза\s+/i, '');
                tbody.innerHTML += `
                    <tr>
                        <td style="border:1px solid #333; padding:5px 8px; font-weight: bold;">Роза</td>
                        <td style="border:1px solid #333; padding:5px 8px;">${cleanVariety}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:center;">${sizeNum}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:center;">${totalPieces}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:right;">${formattedPrice}</td>
                        <td style="border:1px solid #333; padding:5px 8px; text-align:right;">${formattedSum}</td>
                    </tr>
                `;
            });

            let mainCurrencySymbol = totalAmountEur > 0 ? '€' : (totalAmountUsd > 0 ? '$' : '֏');
            let mainTotalValue = totalAmountEur > 0 ? totalAmountEur : (totalAmountUsd > 0 ? totalAmountUsd : totalAmountAmd);

            document.getElementById('st1InvTopAmount').innerText = `${mainCurrencySymbol}${Number(mainTotalValue).toFixed(2).replace('.', ',')}`;
            document.getElementById('st1InvTopUnits').innerText = totalUnits;
            document.getElementById('st1InputBoxes').value = totalBoxes;

            // Автоматический точный расчет веса Нетто и Брутто по сортам для СТ-1
            let st1AutoNetoKg = 0;
            order.items.forEach(item => {
                const fl = flowers.find(f => f.id === item.flowerId) || flowers.find(f => f.name === item.name);
                const pcs = item.pcsPerPack || (fl ? fl.pcsPerPack : 15) || 15;
                const packs = Number(item.packs || 0);
                if (fl && fl.weightPack && Number(fl.weightPack) > 0) {
                    st1AutoNetoKg += packs * Number(fl.weightPack);
                } else if (fl && fl.weightPiece && Number(fl.weightPiece) > 0) {
                    st1AutoNetoKg += (packs * pcs * Number(fl.weightPiece)) / 1000;
                }
            });
            if (st1AutoNetoKg > 0) {
                const boxTare = Number(currentBoxSettings.weightKg || 2.8);
                const st1AutoBrutoKg = st1AutoNetoKg + (totalBoxes * boxTare); // + тара коробок из настроек
                document.getElementById('st1InputNeto').value = Number(st1AutoNetoKg.toFixed(2)).toLocaleString('ru-RU');
                document.getElementById('st1InputBruto').value = Number(st1AutoBrutoKg.toFixed(2)).toLocaleString('ru-RU');
            }

            document.getElementById('printSt1InvoiceModal').classList.add('active');
        };
        window.closeSt1PrintModal = function() { document.getElementById('printSt1InvoiceModal').classList.remove('active'); };

        window.printWarehouseInvoice = function(id) {
            const order = orders.find(o => o.id === id);
            if (!order) return;
            const client = clients.find(c => c.id === order.clientId);
            document.getElementById('whInvOrderId').innerText = order.id;
            document.getElementById('whInvOrderDate').innerText = order.date;
            document.getElementById('whInvClientName').innerText = order.clientName;

            const tbody = document.getElementById('whInvItemsTableBody');
            tbody.innerHTML = '';
            let totalPacks = 0, totalPieces = 0;
            let groupedByCategory = {};

            order.items.forEach((item, idx) => {
                const packs = Number(item.packs || 0);
                totalPacks += packs;
                
                const f = flowers.find(fl => fl.id === item.flowerId) || flowers.find(fl => fl.name === item.name);
                const pcs = (client && client.forceTenPcs) ? 10 : (item.pcsPerPack || (f ? f.pcsPerPack : 15) || 15);
                const itemPieces = packs * pcs;
                totalPieces += itemPieces;

                let cat = (f ? f.category : '') || item.category || 'Одноголовая';
                let sizeVal = item.size || (f ? f.size : '60 см');
                if (!sizeVal.includes('cm') && !sizeVal.includes('см')) sizeVal += ' cm';

                if (!groupedByCategory[cat]) groupedByCategory[cat] = {};
                if (!groupedByCategory[cat][sizeVal]) {
                    groupedByCategory[cat][sizeVal] = { packs: 0, pieces: 0 };
                }
                groupedByCategory[cat][sizeVal].packs += packs;
                groupedByCategory[cat][sizeVal].pieces += itemPieces;

                let sizeStr = sizeVal.includes('cm') || sizeVal.includes('см') ? sizeVal : sizeVal + ' cm';
                let cleanName = item.name.replace(/\s*\(\d+\s*(см|cm)\)/gi, '');
                let displayName = `${cleanName} (${sizeStr})`;

                tbody.innerHTML += `
                    <tr>
                        <td style="border:1px solid #cbd5e1; padding:5px; text-align:center;">${idx+1}</td>
                        <td style="border:1px solid #cbd5e1; padding:5px;"><strong>${displayName}</strong></td>
                        <td style="border:1px solid #cbd5e1; padding:5px; text-align:center; font-weight:bold;">${packs} packs</td>
                        <td style="border:1px solid #cbd5e1; padding:5px; text-align:center;">${pcs} pcs/pack</td>
                        <td style="border:1px solid #cbd5e1; padding:5px; text-align:right; font-weight:bold;">${itemPieces} pcs.</td>
                    </tr>
                `;
            });

            const catTranslations = {
                'Одноголовая': 'Single-head Roses',
                'Кустовая': 'Spray Roses',
                'Эксклюзивная': 'Exclusive Roses'
            };

            let summaryHtmlEn = '';

            for (let [catName, sizesObj] of Object.entries(groupedByCategory)) {
                let icon = '🌹';
                if (catName.includes('Кустовая')) icon = '🌿';
                if (catName.includes('Эксклюзивная')) icon = '🌟';

                let catEn = catTranslations[catName] || catName;

                let catTotalPacks = 0;
                let catTotalPieces = 0;
                let sizesHtmlEn = '';

                for (let [sizeName, data] of Object.entries(sizesObj)) {
                    catTotalPacks += data.packs;
                    catTotalPieces += data.pieces;
                    sizesHtmlEn += `
                        <div style="margin-left: 15px; font-size: 0.78rem;">
                            — ${sizeName.replace('см', 'cm')}: ${data.packs} packs / ${data.pieces} pcs.
                        </div>
                    `;
                }

                summaryHtmlEn += `
                    <div style="margin-bottom: 8px;">
                        <strong>${icon} ${catEn}:</strong>
                        ${sizesHtmlEn}
                        <div style="margin-left: 15px; font-size: 0.78rem; font-weight: bold; color: var(--accent); margin-top: 2px;">
                            Total for «${catEn}»: ${catTotalPacks} packs / ${catTotalPieces} pcs.
                        </div>
                    </div>
                `;
            }

            document.getElementById('whInvCategorySummary').innerHTML = `
                <div style="font-weight:bold; margin-bottom:6px;">Assembly Summary by Types and Sizes:</div>
                <div style="font-size: 0.8rem; line-height: 1.4;">
                    ${summaryHtmlEn}
                </div>
            `;

            document.getElementById('whInvTotalPacks').innerText = totalPacks;
            document.getElementById('whInvTotalPieces').innerText = totalPieces;
            document.getElementById('printWarehouseInvoiceModal').classList.add('active');
        };
        window.closeWarehouseInvoiceModal = function() { document.getElementById('printWarehouseInvoiceModal').classList.remove('active'); };

        window.printPackingList = function(id) {
            const order = orders.find(o => o.id === id);
            if (!order) return;
            document.getElementById('packOrderId').innerText = order.id;
            document.getElementById('packOrderDate').innerText = order.date;
            document.getElementById('packClientName').innerText = order.clientName;

            const tbody = document.getElementById('packItemsTableBody');
            tbody.innerHTML = '';
            let total = 0;
            if (order.boxPacking && order.boxPacking.length > 0) {
                order.boxPacking.forEach(bp => {
                    total += Number(bp.packs || 0);
                    tbody.innerHTML += `
                        <tr>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">Box №${bp.box}</td>
                            <td style="border:1px solid #cbd5e1; padding:4px;">${bp.name} (${bp.size})</td>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">${bp.packs} packs</td>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">Packed</td>
                        </tr>
                    `;
                });
            } else {
                order.items.forEach((item, idx) => {
                    total += Number(item.packs || 0);
                    tbody.innerHTML += `
                        <tr>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">Box №${idx+1}</td>
                            <td style="border:1px solid #cbd5e1; padding:4px;">${item.name} (${item.size})</td>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">${item.packs} packs</td>
                            <td style="border:1px solid #cbd5e1; padding:4px; text-align:center;">Packed</td>
                        </tr>
                    `;
                });
            }
            document.getElementById('packTotalPacks').innerText = total;
            document.getElementById('packTotalBoxes').innerText = Number(order.totalBoxes) > 0 ? Number(order.totalBoxes) : order.items.length;
            document.getElementById('packBoxDimensions').innerText = `${currentBoxSettings.length || 130} × ${currentBoxSettings.width || 40} × ${currentBoxSettings.height || 28} cm`;
            document.getElementById('packBoxWeight').innerText = `${currentBoxSettings.weightKg || 2.8} kg`;
            document.getElementById('printPackingModal').classList.add('active');
        };
        window.closePackingModal = function() { document.getElementById('printPackingModal').classList.remove('active'); };

        let currentOrderSortField = 'date';
        let currentOrderSortDir = 'desc'; // 'asc' или 'desc'

        function parseOrderDateTimestamp(dateStr) {
            if (!dateStr) return 0;
            // Поддержка форматов ДД.ММ.ГГГГ, ДД/ММ/ГГГГ, ГГГГ-ММ-ДД
            const clean = String(dateStr).trim();
            if (clean.includes('.')) {
                const [d, m, y] = clean.split('.');
                return new Date(Number(y), Number(m) - 1, Number(d)).getTime() || 0;
            }
            if (clean.includes('/')) {
                const [d, m, y] = clean.split('/');
                return new Date(Number(y), Number(m) - 1, Number(d)).getTime() || 0;
            }
            return new Date(clean).getTime() || 0;
        }

        window.setOrderSort = function(sortVal) {
            if (!sortVal) return;
            const [field, dir] = sortVal.split('_');
            currentOrderSortField = field;
            currentOrderSortDir = dir;
            updateOrderSortIcons();
            renderOrdersTable();
        };

        window.toggleOrderColSort = function(field) {
            if (currentOrderSortField === field) {
                currentOrderSortDir = currentOrderSortDir === 'asc' ? 'desc' : 'asc';
            } else {
                currentOrderSortField = field;
                currentOrderSortDir = (field === 'price' || field === 'date' || field === 'id') ? 'desc' : 'asc';
            }
            const sel = document.getElementById('orderSortSelect');
            if (sel) {
                const combined = `${currentOrderSortField}_${currentOrderSortDir}`;
                if (sel.querySelector(`option[value="${combined}"]`)) {
                    sel.value = combined;
                }
            }
            updateOrderSortIcons();
            renderOrdersTable();
        };

        function updateOrderSortIcons() {
            const fields = ['id', 'date', 'client', 'price'];
            fields.forEach(f => {
                const icon = document.getElementById(`sortIcon_${f}`);
                if (!icon) return;
                if (f === currentOrderSortField) {
                    icon.innerText = currentOrderSortDir === 'asc' ? '▲' : '▼';
                    icon.style.color = 'var(--primary)';
                    icon.style.fontWeight = 'bold';
                } else {
                    icon.innerText = '⬍';
                    icon.style.color = '#999';
                    icon.style.fontWeight = 'normal';
                }
            });
        }

        function renderOrdersTable() {
            const tbody = document.getElementById('ordersTableBody');
            if (!tbody) return;
            tbody.innerHTML = '';

            const search = (document.getElementById('orderSearchInput')?.value || '').toLowerCase().trim();
            const statusFilter = document.getElementById('orderStatusFilter')?.value || 'ALL';

            let filtered = orders.filter(o => {
                const matchSearch = !search || 
                    (o.id && o.id.toLowerCase().includes(search)) || 
                    (o.clientName && o.clientName.toLowerCase().includes(search)) ||
                    (o.clientPhone && o.clientPhone.toLowerCase().includes(search));
                const matchStatus = statusFilter === 'ALL' || o.status === statusFilter;
                return matchSearch && matchStatus;
            });

            // Применяем сортировку
            filtered.sort((a, b) => {
                let comp = 0;
                if (currentOrderSortField === 'date') {
                    const timeA = parseOrderDateTimestamp(a.date);
                    const timeB = parseOrderDateTimestamp(b.date);
                    comp = timeA - timeB;
                    // Если даты одинаковые — сортируем по ID заказа (сначала более свежий ID)
                    if (comp === 0) comp = (a.id || '').localeCompare(b.id || '', undefined, { numeric: true });
                } else if (currentOrderSortField === 'id') {
                    comp = (a.id || '').localeCompare(b.id || '', undefined, { numeric: true });
                } else if (currentOrderSortField === 'price') {
                    comp = Number(a.totalPrice || 0) - Number(b.totalPrice || 0);
                } else if (currentOrderSortField === 'client') {
                    comp = (a.clientName || '').localeCompare(b.clientName || '', 'ru', { sensitivity: 'base' });
                }
                return currentOrderSortDir === 'asc' ? comp : -comp;
            });

            if (filtered.length === 0) {
                tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; color:#888; padding:2rem;">Заказы не найдены</td></tr>';
                return;
            }

            filtered.forEach(o => {
                tbody.innerHTML += `
                    <tr>
                        <td><strong>${o.id}</strong></td>
                        <td>${o.date || '---'}</td>
                        <td>${o.clientName || '---'}</td>
                        <td><strong>${Number(o.totalPrice || 0).toLocaleString()}</strong></td>
                        <td>
                            <select onchange="db.ref('orders/${o.id}').update({status:this.value})" class="form-control" style="padding:2px; width:120px;">
                                <option value="Новый" ${o.status==='Новый'?'selected':''}>Новый</option>
                                <option value="В работе" ${o.status==='В работе'?'selected':''}>В работе</option>
                                <option value="Выполнен" ${o.status==='Выполнен'?'selected':''}>Выполнен</option>
                                <option value="Отменен" ${o.status==='Отменен'?'selected':''}>Отменен</option>
                            </select>
                        </td>
                        <td>
                            <button class="btn btn-outline btn-sm" onclick="printOrderInvoice('${o.id}')">📄 Invoice (EN)</button>
                            <button class="btn btn-success btn-sm" onclick="printSt1Invoice('${o.id}')">📄 Invoice (ST-1 RU)</button>
                            <button class="btn btn-outline btn-sm" onclick="printWarehouseInvoice('${o.id}')">📋 Склад</button>
                            <button class="btn btn-outline btn-sm" onclick="printPackingList('${o.id}')">📦 Упаковка</button>
                        </td>
                        <td>
                            <button class="btn btn-outline btn-sm" onclick="editOrder('${o.id}')">✏️</button>
                            <button class="btn btn-dark btn-sm" onclick="if(confirm('Удалить?')) db.ref('orders/${o.id}').remove();">🗑️</button>
                        </td>
                    </tr>
                `;
            });
        }

        function populateProcurementFlowerSelect() {
            const sel = document.getElementById('procSelectFlower');
            if (!sel) return;
            sel.innerHTML = '<option value="">-- Выберите сорт со склада --</option>';
            flowers.forEach(f => sel.innerHTML += `<option value="${f.id}">${f.name} (${f.size})</option>`);
        }

        window.openNewProcurementForm = function() {
            document.getElementById('newProcurementSection').style.display = 'block';
            document.getElementById('procFormTitle').innerText = '🌿 Новый Приход роз из теплицы';
            document.getElementById('editingProcId').value = '';
            document.getElementById('procSupplier').value = 'Теплица №1, Раздан';
            document.getElementById('procDocNum').value = 'ПРХ-' + Date.now().toString().slice(-4);
            document.getElementById('procDocNum').readOnly = false;
            document.getElementById('procDate').value = new Date().toISOString().split('T')[0];
            currentProcurementItems = [];
            renderProcurementItemsTable();
        };
        window.closeNewProcurementForm = function() { 
            document.getElementById('newProcurementSection').style.display = 'none'; 
            document.getElementById('editingProcId').value = '';
        };

        window.addProcurementRow = function() {
            const fId = document.getElementById('procSelectFlower').value;
            const packs = parseInt(document.getElementById('procQtyInput').value, 10) || 0;
            if (!fId || packs <= 0) return alert('Выберите сорт и укажите количество пачек!');
            const f = flowers.find(fl => fl.id === fId);
            if (!f) return;
            const pcsPerPack = f.pcsPerPack || 15;
            
            // Если сорт уже есть в списке — просто прибавим пачки
            const existing = currentProcurementItems.find(i => i.flowerId === f.id);
            if (existing) {
                existing.packs += packs;
                existing.pieces = existing.packs * pcsPerPack;
            } else {
                currentProcurementItems.push({
                    flowerId: f.id,
                    name: f.name,
                    size: f.size,
                    pcsPerPack: pcsPerPack,
                    packs: packs,
                    pieces: packs * pcsPerPack
                });
            }
            renderProcurementItemsTable();
        };

        function renderProcurementItemsTable() {
            const tbody = document.getElementById('procurementItemsTable');
            tbody.innerHTML = '';
            let totalPacks = 0;
            let totalPieces = 0;
            currentProcurementItems.forEach((item, idx) => {
                const pcsPerPack = item.pcsPerPack || 15;
                const totalItemPieces = item.packs * pcsPerPack;
                totalPacks += item.packs;
                totalPieces += totalItemPieces;
                tbody.innerHTML += `
                    <tr>
                        <td><strong>${item.name}</strong></td>
                        <td>${item.size}</td>
                        <td style="text-align:center;">
                            <input type="number" class="form-control" style="width:85px; margin:0 auto; text-align:center; padding:3px;" value="${item.packs}" min="1" onchange="currentProcurementItems[${idx}].packs=Math.max(1, parseInt(this.value)||1); currentProcurementItems[${idx}].pieces=currentProcurementItems[${idx}].packs*${pcsPerPack}; renderProcurementItemsTable();">
                        </td>
                        <td style="text-align:center;"><strong>${totalItemPieces} шт.</strong></td>
                        <td><button type="button" class="btn btn-dark btn-sm" onclick="currentProcurementItems.splice(${idx},1); renderProcurementItemsTable();">🗑️</button></td>
                    </tr>
                `;
            });
            const packsEl = document.getElementById('procTotalPacksDisplay');
            const piecesEl = document.getElementById('procTotalPiecesDisplay');
            if (packsEl) packsEl.innerText = totalPacks;
            if (piecesEl) piecesEl.innerText = totalPieces;
        }

        window.handleSaveProcurement = function(e) {
            e.preventDefault();
            if (currentProcurementItems.length === 0) return alert('Добавьте хотя бы один сорт роз в акт прихода!');
            const editingId = document.getElementById('editingProcId').value;
            const docNum = document.getElementById('procDocNum').value || ('ПРХ-' + Date.now().toString().slice(-4));
            const id = editingId || docNum;

            // Если это редактирование существующего документа — сначала отменяем его предыдущее влияние на склад
            if (editingId) {
                const oldDoc = procurements.find(p => p.id === editingId);
                if (oldDoc && oldDoc.items) {
                    oldDoc.items.forEach(oldItem => {
                        let fl = flowers.find(f => f.id === oldItem.flowerId || f.name === oldItem.name);
                        if (fl) {
                            fl.packs = Math.max(0, (fl.packs || 0) - Number(oldItem.packs || 0));
                            fl.stock = Math.max(0, (fl.stock || 0) - (Number(oldItem.packs || 0) * (fl.pcsPerPack || 15)));
                        }
                    });
                }
            }

            // Добавляем новые пришедшие пачки и штуки к складским остаткам
            currentProcurementItems.forEach(item => {
                let fl = flowers.find(f => f.id === item.flowerId || f.name === item.name);
                if (fl) {
                    const pcsPerPack = fl.pcsPerPack || 15;
                    fl.packs = (fl.packs || 0) + Number(item.packs || 0);
                    fl.stock = (fl.stock || 0) + (Number(item.packs || 0) * pcsPerPack);
                }
            });

            const totalPacks = currentProcurementItems.reduce((acc, i) => acc + Number(i.packs || 0), 0);
            const totalPieces = currentProcurementItems.reduce((acc, i) => acc + (Number(i.packs || 0) * (i.pcsPerPack || 15)), 0);

            const docData = {
                id: id,
                supplier: document.getElementById('procSupplier').value,
                date: document.getElementById('procDate').value,
                totalPacks: totalPacks,
                totalPieces: totalPieces,
                items: currentProcurementItems
            };

            db.ref('procurements/' + id).set(docData).then(() => {
                db.ref('inventory').set(flowers);
                closeNewProcurementForm();
                alert(editingId ? 'Акт прихода успешно обновлен и склад пересчитан!' : 'Товар из теплицы успешно оприходован на склад!');
            }).catch(err => alert('Ошибка сохранения: ' + err.message));
        };

        window.editProcurement = function(id) {
            const p = procurements.find(item => item.id === id);
            if (!p) return;
            document.getElementById('newProcurementSection').style.display = 'block';
            document.getElementById('procFormTitle').innerText = '✏️ Редактирование акта прихода: ' + p.id;
            document.getElementById('editingProcId').value = p.id;
            document.getElementById('procSupplier').value = p.supplier || 'Теплица №1, Раздан';
            document.getElementById('procDocNum').value = p.id;
            document.getElementById('procDocNum').readOnly = true;
            document.getElementById('procDate').value = p.date || new Date().toISOString().split('T')[0];
            currentProcurementItems = JSON.parse(JSON.stringify(p.items || []));
            renderProcurementItemsTable();
        };

        window.deleteProcurement = function(id) {
            if (!confirm(`Удалить акт прихода ${id}? Поступившие по нему остатки будут списаны со склада.`)) return;
            const p = procurements.find(item => item.id === id);
            if (p && p.items) {
                p.items.forEach(item => {
                    let fl = flowers.find(f => f.id === item.flowerId || f.name === item.name);
                    if (fl) {
                        fl.packs = Math.max(0, (fl.packs || 0) - Number(item.packs || 0));
                        fl.stock = Math.max(0, (fl.stock || 0) - (Number(item.packs || 0) * (fl.pcsPerPack || 15)));
                    }
                });
                db.ref('inventory').set(flowers);
            }
            db.ref('procurements/' + id).remove().then(() => {
                alert('Акт прихода удален, остатки склада скорректированы.');
            });
        };

        window.printProcurementDoc = function(id) {
            const p = procurements.find(item => item.id === id);
            if (!p) return;

            document.getElementById('prPrintDocNum').innerText = p.id;
            document.getElementById('prPrintDate').innerText = p.date || '---';
            document.getElementById('prPrintSupplier').innerText = p.supplier || 'Теплица №1, Раздан';

            const tbody = document.getElementById('prPrintItemsTableBody');
            tbody.innerHTML = '';

            let totalPacks = 0;
            let totalPieces = 0;
            let groupedByCategory = {};

            (p.items || []).forEach((item, idx) => {
                const packs = Number(item.packs || 0);
                totalPacks += packs;

                const fl = flowers.find(f => f.id === item.flowerId || f.name === item.name);
                const pcs = Number(item.pcsPerPack || (fl ? fl.pcsPerPack : 15) || 15);
                const itemPieces = packs * pcs;
                totalPieces += itemPieces;

                let cat = (fl ? fl.category : '') || item.category || 'Одноголовая';
                let sizeVal = item.size || (fl ? fl.size : '60 см');
                if (!sizeVal.includes('см') && !sizeVal.includes('cm')) sizeVal += ' см';

                if (!groupedByCategory[cat]) groupedByCategory[cat] = {};
                if (!groupedByCategory[cat][sizeVal]) {
                    groupedByCategory[cat][sizeVal] = { packs: 0, pieces: 0 };
                }
                groupedByCategory[cat][sizeVal].packs += packs;
                groupedByCategory[cat][sizeVal].pieces += itemPieces;

                let cleanName = item.name.replace(/\s*\(\d+\s*(см|cm)\)/gi, '');

                tbody.innerHTML += `
                    <tr>
                        <td style="border:1px solid #cbd5e1; padding:6px; text-align:center;">${idx + 1}</td>
                        <td style="border:1px solid #cbd5e1; padding:6px;"><strong>${cleanName}</strong> (${sizeVal})</td>
                        <td style="border:1px solid #cbd5e1; padding:6px; text-align:center; font-weight:bold;">${packs} пач.</td>
                        <td style="border:1px solid #cbd5e1; padding:6px; text-align:center;">${pcs} шт./пач.</td>
                        <td style="border:1px solid #cbd5e1; padding:6px; text-align:right; font-weight:bold;">${itemPieces} шт.</td>
                    </tr>
                `;
            });

            let summaryHtml = '';
            for (let [catName, sizesObj] of Object.entries(groupedByCategory)) {
                let icon = '🌹';
                if (catName.includes('Кустовая')) icon = '🌿';
                if (catName.includes('Эксклюзивная')) icon = '🌟';

                let catTotalPacks = 0;
                let catTotalPieces = 0;
                let sizesHtml = '';

                for (let [sizeName, data] of Object.entries(sizesObj)) {
                    catTotalPacks += data.packs;
                    catTotalPieces += data.pieces;
                    sizesHtml += `
                        <div style="margin-left: 15px; font-size: 0.8rem;">
                            — ${sizeName}: ${data.packs} пач. / ${data.pieces} шт.
                        </div>
                    `;
                }

                summaryHtml += `
                    <div style="margin-bottom: 6px;">
                        <strong>${icon} ${catName}:</strong>
                        ${sizesHtml}
                        <div style="margin-left: 15px; font-size: 0.8rem; font-weight: bold; color: var(--accent); margin-top: 2px;">
                            Итого «${catName}»: ${catTotalPacks} пач. / ${catTotalPieces} шт.
                        </div>
                    </div>
                `;
            }

            document.getElementById('prPrintCategorySummary').innerHTML = `
                <div style="font-weight:bold; margin-bottom:6px;">Сводка прихода по видам и ростовкам:</div>
                <div style="font-size: 0.82rem; line-height: 1.4;">
                    ${summaryHtml}
                </div>
            `;

            document.getElementById('prPrintTotalPacks').innerText = totalPacks;
            document.getElementById('prPrintTotalPieces').innerText = totalPieces;
            document.getElementById('printProcurementModal').classList.add('active');
        };

        window.closePrintProcurementModal = function() {
            document.getElementById('printProcurementModal').classList.remove('active');
        };

        function renderProcurementsTable() {
            const tbody = document.getElementById('procurementsTableBody');
            tbody.innerHTML = '';
            procurements.forEach(p => {
                const totalPacks = p.totalPacks || (p.items || []).reduce((acc, i) => acc + Number(i.packs || 0), 0);
                const totalPieces = p.totalPieces || (p.items || []).reduce((acc, i) => acc + (Number(i.packs || 0) * (i.pcsPerPack || 15)), 0);
                const itemsSummary = (p.items || []).map(i => `${i.name}: ${i.packs} пач.`).join(', ');

                tbody.innerHTML += `
                    <tr>
                        <td><strong>${p.id}</strong></td>
                        <td>${p.date}</td>
                        <td>${p.supplier}</td>
                        <td style="text-align:center;"><strong>${totalPacks}</strong></td>
                        <td style="text-align:center;">${totalPieces}</td>
                        <td style="font-size:0.82rem; color:#444; max-width:260px;">${itemsSummary || '---'}</td>
                        <td style="text-align:center; white-space:nowrap;">
                            <button class="btn btn-outline btn-sm" onclick="printProcurementDoc('${p.id}')" title="Складской акт прихода">📋 Склад</button>
                        </td>
                        <td>
                            <button class="btn btn-outline btn-sm" onclick="editProcurement('${p.id}')">✏️</button>
                            <button class="btn btn-dark btn-sm" onclick="deleteProcurement('${p.id}')">🗑️</button>
                        </td>
                    </tr>
                `;
            });
        }

        window.openAddClientForm = function(id = '') {
            document.getElementById('addClientSection').style.display = 'block';
            if (id) {
                const client = clients.find(c => c.id === id);
                if (client) {
                    document.getElementById('clientFormTitle').innerText = 'Редактировать Клиента';
                    document.getElementById('clientId').value = client.id;
                    document.getElementById('clientName').value = client.name || '';
                    document.getElementById('clientPhone').value = client.phone || '';
                    document.getElementById('clientCity').value = client.city || '';
                    document.getElementById('clientRegNo').value = client.regNo || '';
                    document.getElementById('clientLicense').value = client.license || '';
                    document.getElementById('clientDcci').value = client.dcci || '';
                    document.getElementById('clientAddress').value = client.address || '';
                    document.getElementById('clientForceTenPcs').checked = Boolean(client.forceTenPcs);
                }
            } else {
                document.getElementById('clientFormTitle').innerText = 'Добавить Клиента';
                document.getElementById('clientId').value = '';
                document.getElementById('clientName').value = '';
                document.getElementById('clientPhone').value = '';
                document.getElementById('clientCity').value = '';
                document.getElementById('clientRegNo').value = '';
                document.getElementById('clientLicense').value = '';
                document.getElementById('clientDcci').value = '';
                document.getElementById('clientAddress').value = '';
                document.getElementById('clientForceTenPcs').checked = false;
            }
        };

        window.closeAddClientForm = function() { 
            document.getElementById('addClientSection').style.display = 'none'; 
        };

        window.handleSaveClient = function(e) {
            e.preventDefault();
            const editId = document.getElementById('clientId').value;
            const id = editId || 'CLI-' + Date.now().toString().slice(-6);
            
            const existingClient = clients.find(c => c.id === id);

            const clientData = {
                id, 
                name: document.getElementById('clientName').value,
                phone: document.getElementById('clientPhone').value, 
                city: document.getElementById('clientCity').value,
                regNo: document.getElementById('clientRegNo').value,
                license: document.getElementById('clientLicense').value,
                dcci: document.getElementById('clientDcci').value,
                address: document.getElementById('clientAddress').value,
                forceTenPcs: Boolean(document.getElementById('clientForceTenPcs')?.checked),
                customPrices: existingClient ? (existingClient.customPrices || {}) : {}
            };

            db.ref('clients/' + id).set(clientData).then(() => {
                closeAddClientForm();
                renderClientsTable();
                alert('Клиент успешно сохранен!');
            }).catch(err => {
                alert('Ошибка сохранения: ' + err.message);
            });
        };

        function renderClientsTable() {
            const tbody = document.getElementById('clientsTableBody');
            if (!tbody) return;
            tbody.innerHTML = '';
            
            const search = (document.getElementById('clientSearchInput')?.value || '').toLowerCase();
            
            clients.filter(c => 
                (c.name && c.name.toLowerCase().includes(search)) || 
                (c.phone && c.phone.toLowerCase().includes(search)) || 
                (c.city && c.city.toLowerCase().includes(search))
            ).forEach(c => {
                // Подсчитываем продажи по клиенту для бейджа
                const cOrders = orders.filter(o => o.clientId === c.id || (o.clientName && o.clientName.trim().toLowerCase() === c.name.trim().toLowerCase()));
                const ordersCount = cOrders.length;
                let clientPacks = 0;
                cOrders.forEach(o => (o.items || []).forEach(i => clientPacks += Number(i.packs || 0)));

                tbody.innerHTML += `
                    <tr>
                        <td><strong>${c.name}</strong>${c.forceTenPcs ? ' <span class="role-badge role-manager" style="font-size:0.7rem; margin-left:4px;">10 шт./пач.</span>' : ''}</td>
                        <td>${c.phone}</td>
                        <td>${c.city || ''}</td>
                        <td style="text-align:center;">
                            <button class="btn btn-success btn-sm" onclick="openClientSalesModal('${c.id}')" title="Посмотреть все продажи и историю заказов клиента">
                                📊 Продажи (${ordersCount})
                            </button>
                        </td>
                        <td style="text-align:center;">
                            <button class="btn btn-outline btn-sm" onclick="openClientPricesModal('${c.id}')">⚙️ Прайс</button>
                        </td>
                        <td>
                            <button class="btn btn-outline btn-sm" onclick="openAddClientForm('${c.id}')">✏️</button>
                            <button class="btn btn-dark btn-sm" onclick="if(confirm('Удалить клиента?')) db.ref('clients/${c.id}').remove()">🗑️</button>
                        </td>
                    </tr>
                `;
            });
        }

        function calculateFinance() {
            let income = 0; orders.forEach(o => income += Number(o.totalPrice || 0));
            let expense = 0; procurements.forEach(p => expense += Number(p.totalPrice || 0));
            document.getElementById('finTotalIncome').innerText = income.toLocaleString() + ' ֏';
            document.getElementById('finTotalExpense').innerText = expense.toLocaleString() + ' ֏';
            document.getElementById('finNetProfit').innerText = (income - expense).toLocaleString() + ' ֏';
        }

        function renderCharts() {
            new Chart(document.getElementById('categoryChart').getContext('2d'), { type: 'pie', data: { labels: ['Одноголовые', 'Кустовые', 'Эксклюзивные'], datasets: [{ data: [65, 20, 15], backgroundColor: ['#d45d79', '#2e7d32', '#f59e0b'] }] } });
            new Chart(document.getElementById('revenueChart').getContext('2d'), { type: 'bar', data: { labels: ['Пн', 'Вт', 'Ср', 'Чт', 'Пт', 'Сб', 'Вс'], datasets: [{ label: 'Выручка', data: [150, 210, 180, 250, 320, 480, 410], backgroundColor: '#d45d79' }] } });
        }

        function renderAdminTable() {
            const tbody = document.getElementById('adminTableBody');
            if (!tbody) return;
            tbody.innerHTML = '';
            flowers.forEach((f, idx) => {
                const pcs = Number(f.pcsPerPack || 15);
                const stemWeight = f.weightPiece ? Number(f.weightPiece) : (f.weightPack ? Math.round((Number(f.weightPack) * 1000) / pcs) : '');
                const packWeight = f.weightPack ? Number(f.weightPack) : (f.weightPiece ? Number(((Number(f.weightPiece) * pcs) / 1000).toFixed(3)) : '');

                tbody.innerHTML += `
                    <tr>
                        <td><img src="${getFlowerPhotoUrl(f)}" alt="${f.name}" loading="lazy" decoding="async" data-name="${f.name}" data-orig="${f.image || ''}" onerror="handleFlowerImgError(this)" style="width:36px; height:36px; object-fit:cover; border-radius:4px;"></td>
                        <td>${f.category || 'Одноголовая'}</td>
                        <td><strong>${f.name}</strong></td>
                        <td>${f.size}</td>
                        <td style="text-align:center;"><input type="number" class="stock-direct-input" value="${pcs}" onchange="flowers[${idx}].pcsPerPack=Number(this.value); db.ref('inventory').set(flowers);"></td>
                        <td style="text-align:center;">
                            <input type="number" class="stock-direct-input" style="width:70px;" value="${stemWeight}" placeholder="г" step="1" onchange="onFlowerStemWeightChange(${idx}, this.value)">
                        </td>
                        <td style="text-align:center;">
                            <input type="number" class="stock-direct-input" style="width:75px;" value="${packWeight}" placeholder="кг" step="0.01" onchange="onFlowerPackWeightChange(${idx}, this.value)">
                        </td>
                        <td style="text-align:center;"><input type="number" class="stock-direct-input" value="${f.packs || 0}" onchange="flowers[${idx}].packs=Number(this.value); db.ref('inventory').set(flowers);"></td>
                        <td style="text-align:center;"><input type="number" class="stock-direct-input" value="${f.stock || 0}" onchange="flowers[${idx}].stock=Number(this.value); db.ref('inventory').set(flowers);"></td>
                        <td>
                            <div class="stock-action-box">
                                <input type="number" id="batch_${idx}" class="stock-num-input" value="10">
                                <button class="btn btn-success btn-sm" onclick="flowers[${idx}].packs=(flowers[${idx}].packs||0)+Number(document.getElementById('batch_${idx}').value); db.ref('inventory').set(flowers);">+</button>
                                <button class="btn btn-danger btn-sm" onclick="flowers[${idx}].packs=(flowers[${idx}].packs||0)-Number(document.getElementById('batch_${idx}').value); db.ref('inventory').set(flowers);">-</button>
                            </div>
                        </td>
                        <td>
                            <button class="btn btn-outline btn-sm" onclick="editFlower('${f.id}')">✏️</button>
                            <button class="btn btn-dark btn-sm" onclick="flowers=flowers.filter(x=>x.id!=='${f.id}'); db.ref('inventory').set(flowers);">🗑️</button>
                        </td>
                    </tr>
                `;
            });
        }

        window.onFlowerStemWeightChange = function(idx, val) {
            const stemG = Number(val);
            const pcs = Number(flowers[idx].pcsPerPack || 15);
            flowers[idx].weightPiece = stemG > 0 ? stemG : 0;
            flowers[idx].weightPack = stemG > 0 ? Number(((stemG * pcs) / 1000).toFixed(3)) : 0;
            db.ref('inventory').set(flowers);
        };

        window.onFlowerPackWeightChange = function(idx, val) {
            const packKg = Number(val);
            const pcs = Number(flowers[idx].pcsPerPack || 15);
            flowers[idx].weightPack = packKg > 0 ? packKg : 0;
            flowers[idx].weightPiece = packKg > 0 ? Math.round((packKg * 1000) / pcs) : 0;
            db.ref('inventory').set(flowers);
        };

        window.onFormStemWeightInput = function(val) {
            const stemG = Number(val);
            const pcs = Number(document.getElementById('flowerPcsPerPack').value || 15);
            const packInput = document.getElementById('flowerWeightPack');
            if (packInput) {
                packInput.value = (stemG > 0 && pcs > 0) ? ((stemG * pcs) / 1000).toFixed(2) : '';
            }
        };

        window.onFormPackWeightInput = function(val) {
            const packKg = Number(val);
            const pcs = Number(document.getElementById('flowerPcsPerPack').value || 15);
            const stemInput = document.getElementById('flowerWeightPiece');
            if (stemInput) {
                stemInput.value = (packKg > 0 && pcs > 0) ? Math.round((packKg * 1000) / pcs) : '';
            }
        };

        window.recalcFormWeights = function() {
            const stemVal = document.getElementById('flowerWeightPiece')?.value;
            if (stemVal) onFormStemWeightInput(stemVal);
        };

        window.handleFlowerFormSubmit = function(e) {
            e.preventDefault();
            const id = document.getElementById('editItemId').value || 'FLW-' + Date.now() + '-' + Math.random().toString(36).substring(2, 9);
            const pcs = Number(document.getElementById('flowerPcsPerPack').value || 15);
            const wPiece = Number(document.getElementById('flowerWeightPiece').value || 0);
            const wPack = Number(document.getElementById('flowerWeightPack').value || 0);

            const newItem = {
                id, category: document.getElementById('flowerCategory').value,
                name: document.getElementById('flowerName').value, size: document.getElementById('flowerSize').value,
                pcsPerPack: pcs,
                weightPiece: wPiece > 0 ? wPiece : (wPack > 0 ? Math.round((wPack * 1000) / pcs) : 0),
                weightPack: wPack > 0 ? wPack : (wPiece > 0 ? Number(((wPiece * pcs) / 1000).toFixed(3)) : 0),
                packs: Number(document.getElementById('flowerPacks').value || 0),
                stock: Number(document.getElementById('flowerStock').value || 0),
                image: document.getElementById('flowerImage').value || DEFAULT_FLOWER_IMAGE
            };
            let idx = flowers.findIndex(f => f.id === id);
            if (idx >= 0) flowers[idx] = newItem; else flowers.push(newItem);
            db.ref('inventory').set(flowers);
            showWarehouseSection('list');
        };

        window.editFlower = function(id) {
            const f = flowers.find(fl => fl.id === id);
            if (!f) return;
            showWarehouseSection('add');
            document.getElementById('flowerFormTitle').innerText = 'Изменить Сорт';
            document.getElementById('editItemId').value = f.id;
            document.getElementById('flowerCategory').value = f.category || 'Одноголовая';
            document.getElementById('flowerName').value = f.name;
            document.getElementById('flowerSize').value = f.size;
            document.getElementById('flowerPcsPerPack').value = f.pcsPerPack || 15;
            document.getElementById('flowerWeightPiece').value = f.weightPiece || '';
            document.getElementById('flowerWeightPack').value = f.weightPack || '';
            document.getElementById('flowerPacks').value = f.packs || 0;
            document.getElementById('flowerStock').value = f.stock || 0;
            document.getElementById('flowerImage').value = f.image || DEFAULT_FLOWER_IMAGE;
        };

        function renderRolesTable() {
            const tbody = document.getElementById('rolesTableBody');
            tbody.innerHTML = '';
            db.ref('users').once('value', (s) => {
                const users = s.val() ? Object.entries(s.val()) : [];
                users.forEach(([uid, u]) => {
                    tbody.innerHTML += `<tr><td><strong>${u.name || ''}</strong></td><td>${u.email}</td><td>${getRoleBadge(u.role)}</td><td><select onchange="db.ref('users/${uid}').update({role:this.value})" class="form-control" style="padding:2px;"><option value="Blocked" ${u.role==='Blocked'?'selected':''}>Blocked</option><option value="Manager" ${u.role==='Manager'?'selected':''}>Manager</option><option value="Admin" ${u.role==='Admin'?'selected':''}>Admin</option></select></td></tr>`;
                });
            });
        }
            // Закрытие модальных окон при клике на темный фон вне окна и по клавише Escape
        document.addEventListener('DOMContentLoaded', () => {
            document.querySelectorAll('.modal').forEach(m => {
                m.addEventListener('click', (e) => {
                    if (e.target === m) {
                        m.classList.remove('active');
                    }
                });
            });

            window.addEventListener('keydown', (e) => {
                if (e.key === 'Escape') {
                    // Сначала закрываем верхнее окно (документ, редактирование, прайс)
                    const topModals = [
                        'printInvoiceModal', 'printSt1InvoiceModal', 'printWarehouseInvoiceModal', 'printPackingModal',
                        'saveOrderModal', 'clientPricesModal', 'clientSalesModal', 'boxSettingsModal', 'printProcurementModal'
                    ];
                    const openTop = topModals.find(id => document.getElementById(id)?.classList.contains('active'));
                    if (openTop) {
                        document.getElementById(openTop).classList.remove('active');
                        return;
                    }
                    // Если верхних окон нет — закрываем базовое окно списка
                    const baseModals = ['ordersModal', 'clientsModal', 'procurementsModal', 'financeModal', 'analyticsModal', 'rolesModal', 'adminModal', 'backupModal'];
                    const openBase = baseModals.find(id => document.getElementById(id)?.classList.contains('active'));
                    if (openBase) {
                        document.getElementById(openBase).classList.remove('active');
                    }
                }
            });
        });
            let activeSalesClientId = null;

        window.openClientSalesModal = function(clientId) {
            const client = clients.find(c => c.id === clientId);
            if (!client) return;
            activeSalesClientId = clientId;
            document.getElementById('clientSalesTitleName').innerText = client.name;
            renderClientSalesData(clientId);
            document.getElementById('clientSalesModal').classList.add('active');
        };

        window.closeClientSalesModal = function() {
            document.getElementById('clientSalesModal').classList.remove('active');
            activeSalesClientId = null;
        };

        function renderClientSalesData(clientId) {
            const client = clients.find(c => c.id === clientId);
            if (!client) return;

            const cOrders = orders.filter(o => 
                o.clientId === clientId || 
                (o.clientName && o.clientName.trim().toLowerCase() === client.name.trim().toLowerCase())
            );

            // Сортировка: свежие заказы вверху
            cOrders.sort((a, b) => (b.id || '').localeCompare(a.id || ''));

            let totalPacks = 0;
            let totalPieces = 0;
            let sumAmd = 0;
            let sumUsd = 0;
            let sumEur = 0;
            let hasAmd = false;
            let hasUsd = false;
            let hasEur = false;

            const tbody = document.getElementById('clientSalesTableBody');
            tbody.innerHTML = '';

            cOrders.forEach(o => {
                let orderPacks = 0;
                let orderPieces = 0;
                let itemsDescList = [];

                (o.items || []).forEach(item => {
                    const packs = Number(item.packs || 0);
                    const pcsPerPack = client.forceTenPcs ? 10 : Number(item.pcsPerPack || 15);
                    const pieces = packs * pcsPerPack;
                    orderPacks += packs;
                    orderPieces += pieces;

                    const price = Number(item.price || 0);
                    const curr = item.currency || 'AMD';
                    const cost = curr === 'AMD' ? (packs * price) : (pieces * price);

                    if (curr === 'EUR') { sumEur += cost; hasEur = true; }
                    else if (curr === 'USD') { sumUsd += cost; hasUsd = true; }
                    else { sumAmd += cost; hasAmd = true; }

                    const sym = curr === 'EUR' ? '€' : (curr === 'USD' ? '$' : '֏');
                    itemsDescList.push(`${item.name} (${item.size}): ${packs} пач. [${pieces} шт.] по ${price} ${sym}`);
                });

                totalPacks += orderPacks;
                totalPieces += orderPieces;

                // Если в заказе не было разбивки по валютам в items, берем o.totalPrice
                let orderSumDisplay = '';
                if ((o.items || []).length > 0) {
                    let oSumAmd = 0, oSumUsd = 0, oSumEur = 0;
                    (o.items || []).forEach(i => {
                        const pcks = Number(i.packs || 0);
                        const pcs = client.forceTenPcs ? 10 : Number(i.pcsPerPack || 15);
                        const prc = Number(i.price || 0);
                        let cst = i.currency === 'AMD' ? (pcks * prc) : (pcks * pcs * prc);
                        if (i.currency === 'EUR') oSumEur += cst;
                        else if (i.currency === 'USD') oSumUsd += cst;
                        else oSumAmd += cst;
                    });
                    let parts = [];
                    if (oSumAmd > 0) parts.push(`${Math.round(oSumAmd).toLocaleString()} ֏`);
                    if (oSumUsd > 0) parts.push(`${Number(oSumUsd).toFixed(2).replace('.', ',')} $`);
                    if (oSumEur > 0) parts.push(`${Number(oSumEur).toFixed(2).replace('.', ',')} €`);
                    orderSumDisplay = parts.join(' + ') || `${Number(o.totalPrice || 0).toLocaleString()} ֏`;
                } else {
                    orderSumDisplay = `${Number(o.totalPrice || 0).toLocaleString()} ֏`;
                    sumAmd += Number(o.totalPrice || 0);
                    hasAmd = true;
                }

                tbody.innerHTML += `
                    <tr>
                        <td><strong>${o.id}</strong></td>
                        <td>${o.date || '---'}</td>
                        <td style="text-align:center; font-weight:bold;">${orderPacks}</td>
                        <td style="text-align:center;">${orderPieces}</td>
                        <td style="font-weight:bold; color:var(--primary);">${orderSumDisplay}</td>
                        <td><span class="role-badge ${o.status === 'Выполнен' ? 'role-admin' : 'role-manager'}">${o.status || 'Новый'}</span></td>
                        <td style="text-align:center; white-space:nowrap;">
                            <button class="btn btn-outline btn-sm" onclick="printOrderInvoice('${o.id}')" title="Инвойс EN">📄 EN</button>
                            <button class="btn btn-success btn-sm" onclick="printSt1Invoice('${o.id}')" title="Инвойс СТ-1 RU">📄 СТ-1</button>
                            <button class="btn btn-outline btn-sm" onclick="printWarehouseInvoice('${o.id}')" title="Складской лист сбора">📋 Склад</button>
                        </td>
                    </tr>
                `;
            });

            if (cOrders.length === 0) {
                tbody.innerHTML = '<tr><td colspan="7" style="text-align:center; color:#888; padding:1.5rem;">У этого клиента пока нет сохраненных заказов</td></tr>';
            }

            // Итоговые карточки
            document.getElementById('clientSalesOrdersCount').innerText = cOrders.length;
            document.getElementById('clientSalesVolume').innerText = `${totalPacks} пач. / ${totalPieces} шт.`;

            let totalMoneyStrParts = [];
            if (hasAmd && sumAmd > 0) totalMoneyStrParts.push(`${Math.round(sumAmd).toLocaleString()} ֏`);
            if (hasUsd && sumUsd > 0) totalMoneyStrParts.push(`${Number(sumUsd).toFixed(2).replace('.', ',')} $`);
            if (hasEur && sumEur > 0) totalMoneyStrParts.push(`${Number(sumEur).toFixed(2).replace('.', ',')} €`);
            document.getElementById('clientSalesTotalMoney').innerText = totalMoneyStrParts.join(' + ') || '0 ֏';
        }

        window.exportClientSalesExcel = function() {
            if (!activeSalesClientId) return;
            const client = clients.find(c => c.id === activeSalesClientId);
            if (!client) return;

            const cOrders = orders.filter(o => 
                o.clientId === client.id || 
                (o.clientName && o.clientName.trim().toLowerCase() === client.name.trim().toLowerCase())
            );
            if (cOrders.length === 0) return alert('У клиента нет заказов для выгрузки!');

            const wb = XLSX.utils.book_new();
            const wsData = [
                [`🌸 РОУЗ ГАРДЕН — ИСТОРИЯ ПРОДАЖ: ${client.name}`],
                [`Телефон: ${client.phone || '---'} | Город: ${client.city || '---'}`],
                [],
                ["№ Заказа", "Дата", "Статус", "Сорт роз", "Размер", "Кол-во пачек", "Штук/пач", "Всего штук", "Цена", "Валюта", "Сумма по позиции"]
            ];

            let grandTotalPacks = 0;
            let grandTotalPieces = 0;

            cOrders.forEach(o => {
                (o.items || []).forEach(item => {
                    const packs = Number(item.packs || 0);
                    const pcsPerPack = client.forceTenPcs ? 10 : Number(item.pcsPerPack || 15);
                    const pieces = packs * pcsPerPack;
                    const price = Number(item.price || 0);
                    const curr = item.currency || 'AMD';
                    const cost = curr === 'AMD' ? (packs * price) : (pieces * price);
                    grandTotalPacks += packs;
                    grandTotalPieces += pieces;

                    wsData.push([
                        o.id,
                        o.date || '',
                        o.status || '',
                        item.name || '',
                        item.size || '',
                        packs,
                        pcsPerPack,
                        pieces,
                        price,
                        item.currency || 'AMD',
                        cost
                    ]);
                });
            });

            wsData.push([]);
            wsData.push(["ИТОГО ПО КЛИЕНТУ", "", "", "", "", grandTotalPacks, "", grandTotalPieces, "", "", ""]);

            const ws = XLSX.utils.aoa_to_sheet(wsData);
            XLSX.utils.book_append_sheet(wb, ws, "Продажи");
            XLSX.writeFile(wb, `Sales_${client.name.replace(/\s+/g, '_')}_${Date.now()}.xlsx`);
        };

            // --- РЕЗЕРВНОЕ КОПИРОВАНИЕ И ВОССТАНОВЛЕНИЕ БАЗЫ ДАННЫХ ---
        window.openBackupModal = function() {
            document.getElementById('backupModal').classList.add('active');
        };

        window.closeBackupModal = function() {
            document.getElementById('backupModal').classList.remove('active');
        };

        window.downloadDatabaseBackup = function() {
            db.ref().once('value').then(snapshot => {
                const data = snapshot.val() || {};
                const now = new Date();
                const dateStr = now.toISOString().slice(0, 10);
                const timeStr = now.toTimeString().slice(0, 8).replace(/:/g, '-');
                const filename = `RoseGarden_Database_Backup_${dateStr}_${timeStr}.json`;

                const jsonStr = JSON.stringify(data, null, 2);
                const blob = new Blob([jsonStr], { type: 'application/json' });
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = filename;
                document.body.appendChild(a);
                a.click();
                document.body.removeChild(a);
                URL.revokeObjectURL(url);
            }).catch(err => alert('Ошибка при создании бэкапа: ' + err.message));
        };

        window.restoreDatabaseBackup = function(event) {
            const file = event.target.files[0];
            if (!file) return;

            if (!confirm('Вы уверены, что хотите восстановить базу из файла? Все текущие данные базы данных будут перезаписаны!')) {
                event.target.value = '';
                return;
            }

            const reader = new FileReader();
            reader.onload = function(e) {
                try {
                    const parsedData = JSON.parse(e.target.result);
                    if (!parsedData || typeof parsedData !== 'object') {
                        throw new Error('Некорректная структура файла');
                    }

                    // Восстанавливаем в корень базы данных Firebase
                    db.ref().set(parsedData).then(() => {
                        alert('База данных успешно восстановлена из резервной копии!');
                        closeBackupModal();
                    }).catch(err => alert('Ошибка записи в базу: ' + err.message));
                } catch(err) {
                    alert('Не удалось прочитать файл бэкапа: ' + err.message);
                }
                event.target.value = '';
            };
            reader.readAsText(file);
        };

            // Автоматический пересчет веса Брутто = Нетто + (Количество коробок * Вес коробки)
        window.recalcInvoiceBrutoWeight = function(lang) {
            if (lang === 'en') {
                const netoStr = document.getElementById('inputNeto')?.value || '0';
                const boxesStr = document.getElementById('inputBoxes')?.value || '0';
                const boxWeightStr = document.getElementById('inputBoxWeight')?.value || '2.8';

                const neto = parseFloat(netoStr.replace(',', '.')) || 0;
                const boxes = parseInt(boxesStr, 10) || 0;
                const boxWeight = parseFloat(boxWeightStr.replace(',', '.')) || 0;

                const bruto = neto + (boxes * boxWeight);
                const brutoEl = document.getElementById('inputBruto');
                if (brutoEl && bruto > 0) {
                    brutoEl.value = Number(bruto.toFixed(2)).toLocaleString('ru-RU');
                }
            } else {
                const netoStr = document.getElementById('st1InputNeto')?.value || '0';
                const boxesStr = document.getElementById('st1InputBoxes')?.value || '0';
                const boxWeightStr = document.getElementById('st1InputBoxWeight')?.value || '2.8';

                const neto = parseFloat(netoStr.replace(',', '.')) || 0;
                const boxes = parseInt(boxesStr, 10) || 0;
                const boxWeight = parseFloat(boxWeightStr.replace(',', '.')) || 0;

                const bruto = neto + (boxes * boxWeight);
                const brutoEl = document.getElementById('st1InputBruto');
                if (brutoEl && bruto > 0) {
                    brutoEl.value = Number(bruto.toFixed(2)).toLocaleString('ru-RU');
                }
            }
        };

            // --- УПРАВЛЕНИЕ ПАРАМЕТРАМИ И ВЕСОМ КОРОБКИ ---
        let currentBoxSettings = {
            length: 130,
            width: 40,
            height: 28,
            weightKg: 2.8,
            capacityPacks: 20
        };

        // Загрузка настроек коробки из Firebase и локального кэша
        try {
            const cachedBox = localStorage.getItem('rosegarden_box_settings');
            if (cachedBox) currentBoxSettings = Object.assign(currentBoxSettings, JSON.parse(cachedBox));
        } catch(e) {}

        db.ref('settings/box').on('value', (s) => {
            const val = s.val();
            if (val) {
                currentBoxSettings = Object.assign(currentBoxSettings, val);
                try { localStorage.setItem('rosegarden_box_settings', JSON.stringify(currentBoxSettings)); } catch(e) {}
            }
        });

        window.openBoxSettingsModal = function() {
            document.getElementById('boxLength').value = currentBoxSettings.length || 130;
            document.getElementById('boxWidth').value = currentBoxSettings.width || 40;
            document.getElementById('boxHeight').value = currentBoxSettings.height || 28;
            document.getElementById('boxWeightKg').value = currentBoxSettings.weightKg || 2.8;
            document.getElementById('boxCapacityPacks').value = currentBoxSettings.capacityPacks || 20;
            calcBoxVolumeAndSummary();
            document.getElementById('boxSettingsModal').classList.add('active');
        };

        window.closeBoxSettingsModal = function() {
            document.getElementById('boxSettingsModal').classList.remove('active');
        };

        window.calcBoxVolumeAndSummary = function() {
            const l = parseFloat(document.getElementById('boxLength')?.value) || 0;
            const w = parseFloat(document.getElementById('boxWidth')?.value) || 0;
            const h = parseFloat(document.getElementById('boxHeight')?.value) || 0;
            const volumeM3 = ((l * w * h) / 1000000).toFixed(3);
            const volInput = document.getElementById('boxVolumeM3');
            if (volInput) volInput.value = `${volumeM3} м³`;
        };

        window.handleSaveBoxSettings = function(e) {
            e.preventDefault();
            currentBoxSettings = {
                length: parseFloat(document.getElementById('boxLength').value) || 130,
                width: parseFloat(document.getElementById('boxWidth').value) || 40,
                height: parseFloat(document.getElementById('boxHeight').value) || 28,
                weightKg: parseFloat(document.getElementById('boxWeightKg').value) || 2.8,
                capacityPacks: parseInt(document.getElementById('boxCapacityPacks').value, 10) || 20
            };

            db.ref('settings/box').set(currentBoxSettings).then(() => {
                localStorage.setItem('rosegarden_box_settings', JSON.stringify(currentBoxSettings));
                alert('Параметры и вес коробки успешно сохранены!');
                closeBoxSettingsModal();
            }).catch(err => alert('Ошибка сохранения: ' + err.message));
        };

            // --- ПЕРЕВОД АДРЕСА КЛИЕНТА В ПЕЧАТНОЙ ФОРМЕ ИНВОЙСА ---
        window.translateInvoiceText = async function(spanId, targetLang) {
            const el = document.getElementById(spanId);
            if (!el) return;
            const originalText = (el.innerText || '').trim();
            if (!originalText || originalText === '---') return;

            const btn = el.parentElement ? el.parentElement.querySelector('button') : null;
            const prevBtnText = btn ? btn.innerText : '';
            if (btn) {
                btn.disabled = true;
                btn.innerText = '⏳...';
            }

            try {
                // Бесплатный запрос к API переводчика
                const url = `https://translate.googleapis.com/translate_a/single?client=gtx&sl=auto&tl=${targetLang}&dt=t&q=${encodeURIComponent(originalText)}`;
                const res = await fetch(url);
                if (res.ok) {
                    const data = await res.json();
                    if (data && data[0]) {
                        const translated = data[0].map(item => item[0]).join('');
                        if (translated && translated.trim()) {
                            el.innerText = translated.trim();
                            if (btn) { btn.disabled = false; btn.innerText = prevBtnText; }
                            return;
                        }
                    }
                }
                throw new Error('Network fallback');
            } catch (err) {
                // Резервный офлайн-перевод/транслитерация ключевых адресных слов
                el.innerText = offlineTranslateAddress(originalText, targetLang);
            }

            if (btn) {
                btn.disabled = false;
                btn.innerText = prevBtnText;
            }
        };

        function offlineTranslateAddress(text, targetLang) {
            let res = text;
            if (targetLang === 'ru') {
                const dictEnRu = [
                    [/\bThe Netherlands\b/gi, 'Нидерланды'],
                    [/\bNetherlands\b/gi, 'Нидерланды'],
                    [/\bKazakhstan\b/gi, 'Казахстан'],
                    [/\bArmenia\b/gi, 'Армения'],
                    [/\bRussia\b/gi, 'Россия'],
                    [/\bStreet\b/gi, 'ул.'],
                    [/\bStr\.\b/gi, 'ул.'],
                    [/\bAvenue\b/gi, 'пр-т'],
                    [/\bAve\.\b/gi, 'пр-т'],
                    [/\bBuilding\b/gi, 'зд.'],
                    [/\bBldg\.\b/gi, 'зд.'],
                    [/\bOffice\b/gi, 'офис'],
                    [/\bAlmaty\b/gi, 'Алматы'],
                    [/\bAstana\b/gi, 'Астана'],
                    [/\bYerevan\b/gi, 'Ереван'],
                    [/\bMoscow\b/gi, 'Москва']
                ];
                dictEnRu.forEach(([regex, rep]) => { res = res.replace(regex, rep); });
                // Транслитерация оставшейся латиницы в кириллицу
                const map = {
                    'shch':'щ','sch':'щ','yo':'ё','zh':'ж','kh':'х','ts':'ц','ch':'ч','sh':'ш','yu':'ю','ya':'я',
                    'a':'а','b':'б','v':'в','g':'г','d':'д','e':'е','z':'з','i':'и','y':'й','k':'к','l':'л',
                    'm':'м','n':'н','o':'о','p':'п','r':'р','s':'с','t':'т','u':'у','f':'ф','h':'х','c':'к',
                    'w':'в','x':'кс','q':'к','j':'дж'
                };
                res = res.replace(/[A-Za-z]+/g, word => {
                    let w = word.toLowerCase();
                    for (let [k, v] of Object.entries(map)) {
                        w = w.split(k).join(v);
                    }
                    return word[0] === word[0].toUpperCase() ? w.charAt(0).toUpperCase() + w.slice(1) : w;
                });
            } else {
                const dictRuEn = [
                    [/\bНидерланды\b/gi, 'The Netherlands'],
                    [/\bКазахстан\b/gi, 'Kazakhstan'],
                    [/\bАрмения\b/gi, 'Armenia'],
                    [/\bРоссия\b/gi, 'Russia'],
                    [/\bул\.\s*/gi, 'St. '],
                    [/\bулица\s*/gi, 'St. '],
                    [/\bпр-т\s*/gi, 'Ave. '],
                    [/\bпроспект\s*/gi, 'Ave. '],
                    [/\bд\.\s*/gi, 'bldg. '],
                    [/\bдом\s*/gi, 'bldg. '],
                    [/\bг\.\s*/gi, ''],
                    [/\bгород\s*/gi, ''],
                    [/\bАлматы\b/gi, 'Almaty'],
                    [/\bАстана\b/gi, 'Astana'],
                    [/\bЕреван\b/gi, 'Yerevan'],
                    [/\bМосква\b/gi, 'Moscow']
                ];
                dictRuEn.forEach(([regex, rep]) => { res = res.replace(regex, rep); });
                const mapRu = {
                    'а':'a','б':'b','в':'v','г':'g','д':'d','е':'e','ё':'yo','ж':'zh','з':'z','и':'i','й':'y',
                    'к':'k','л':'l','м':'m','н':'n','о':'o','п':'p','р':'r','с':'s','т':'t','у':'u','ф':'f',
                    'х':'kh','ц':'ts','ч':'ch','ш':'sh','щ':'shch','ъ':'','ы':'y','ь':'','э':'e','ю':'yu','я':'ya'
                };
                res = res.replace(/[А-Яа-яЁё]+/g, word => {
                    let out = '';
                    for (let ch of word) {
                        let low = ch.toLowerCase();
                        let tr = mapRu[low] !== undefined ? mapRu[low] : ch;
                        out += (ch !== low && tr) ? tr.charAt(0).toUpperCase() + tr.slice(1) : tr;
                    }
                    return out;
                });
            }
            return res;
        }

    
        window.checkEmptyPrint = function(el) {
            const row = el.closest('p');
            if (row) {
                const text = (el.innerText || '').trim();
                if (!text || text === '---' || text === '-') {
                    row.classList.add('hide-empty-print');
                } else {
                    row.classList.remove('hide-empty-print');
                }
            }
        };

    
        // Самовосстановление базы при дублях ID (побочный эффект Excel импорта)
        function healDuplicateIds(flowersArray) {
            let changed = false;
            const seenIds = new Set();
            flowersArray.forEach(f => {
                if (!f.id || seenIds.has(f.id)) {
                    f.id = 'FLW-' + Date.now() + '-' + Math.random().toString(36).substring(2, 9);
                    changed = true;
                }
                seenIds.add(f.id);
            });
            if (changed) {
                console.log("🛠 База данных исправлена: устранены дубликаты ID сортов.");
                db.ref('inventory').set(flowersArray);
            }
        }

    
        // --- ЗАГРУЗКА ПРОДАЖИ (ЗАКАЗА) ИЗ EXCEL (Список для инвойса / По коробкам) ---
        window.importOrderFromExcel = function(e) {
            const file = e.target.files[0];
            if (!file) return;

            const reader = new FileReader();
            reader.onload = function(evt) {
                try {
                    const data = new Uint8Array(evt.target.result);
                    const workbook = XLSX.read(data, { type: 'array' });

                    const normalizeSize = (val) => {
                        const num = String(val || '').replace(/[^0-9]/g, '');
                        return num ? (num + ' см') : '60 см';
                    };

                    const normalizeCategory = (val) => {
                        const s = String(val || '').toLowerCase();
                        if (s.includes('куст') || s.includes('spray')) return 'Кустовая';
                        if (s.includes('экскл') || s.includes('excl')) return 'Эксклюзивная';
                        return 'Одноголовая';
                    };

                    const findColIdx = (headerRow, keywords) => {
                        for (let i = 0; i < headerRow.length; i++) {
                            const cell = String(headerRow[i] || '').toLowerCase().trim();
                            if (keywords.some(k => cell.includes(k))) return i;
                        }
                        return -1;
                    };

                    // 1. Сначала пробуем найти лист "По коробкам" для получения точного числа коробок и упаковочного листа
                    let parsedBoxPacking = [];
                    let detectedTotalBoxes = 0;
                    const boxSheetName = workbook.SheetNames.find(n => n.toLowerCase().includes('короб') || n.toLowerCase().includes('box'));
                    if (boxSheetName) {
                        const bRows = XLSX.utils.sheet_to_json(workbook.Sheets[boxSheetName], { header: 1, defval: "" });
                        let bHeaderIdx = -1;
                        for (let r = 0; r < Math.min(10, bRows.length); r++) {
                            const rowStr = bRows[r].map(c => String(c || '').toLowerCase()).join(' ');
                            if ((rowStr.includes('коробк') || rowStr.includes('box')) && (rowStr.includes('сорт') || rowStr.includes('variety'))) {
                                bHeaderIdx = r;
                                break;
                            }
                        }
                        if (bHeaderIdx >= 0) {
                            const hdr = bRows[bHeaderIdx];
                            const colBox = findColIdx(hdr, ['короб', 'box']);
                            const colName = findColIdx(hdr, ['сорт', 'variety', 'наименован']);
                            const colCat = findColIdx(hdr, ['тип', 'вид', 'катег']);
                            const colSize = findColIdx(hdr, ['ростовк', 'размер', 'см', 'size']);
                            const colPacks = findColIdx(hdr, ['пачек', 'пач', 'pack']);
                            const colPcs = findColIdx(hdr, ['шт./пач', 'шт. в пач', 'шт/пач', 'pcs']);

                            for (let r = bHeaderIdx + 1; r < bRows.length; r++) {
                                const row = bRows[r];
                                const boxVal = String(row[colBox] || '').trim();
                                const nameVal = String(row[colName] || '').trim();
                                if (!nameVal || boxVal.toLowerCase().includes('итого') || nameVal.toLowerCase().includes('всего')) continue;
                                const boxNum = parseInt(boxVal, 10);
                                const packsVal = parseInt(row[colPacks], 10) || 0;
                                if (!boxNum || packsVal <= 0) continue;

                                if (boxNum > detectedTotalBoxes) detectedTotalBoxes = boxNum;
                                const catVal = colCat >= 0 ? normalizeCategory(row[colCat]) : 'Одноголовая';
                                const sizeVal = colSize >= 0 ? normalizeSize(row[colSize]) : '60 см';
                                const pcsVal = colPcs >= 0 ? (parseInt(row[colPcs], 10) || (catVal === 'Одноголовая' ? 15 : 10)) : (catVal === 'Одноголовая' ? 15 : 10);

                                parsedBoxPacking.push({
                                    box: boxNum,
                                    name: nameVal,
                                    category: catVal,
                                    size: sizeVal,
                                    packs: packsVal,
                                    pcsPerPack: pcsVal
                                });
                            }
                        }
                    }

                    // 2. Ищем основной лист для инвойса ("Список для инвойса" или первый подходящий лист)
                    let invSheetName = workbook.SheetNames.find(n =>
                        n.toLowerCase().includes('инвойс') ||
                        n.toLowerCase().includes('invoice') ||
                        n.toLowerCase().includes('список') ||
                        n.toLowerCase().includes('заказ')
                    ) || workbook.SheetNames[0];

                    const rows = XLSX.utils.sheet_to_json(workbook.Sheets[invSheetName], { header: 1, defval: "" });
                    if (rows.length === 0) return alert('Выбранный Excel-файл пуст!');

                    // Ищем строку заголовков таблицы
                    let headerRowIdx = -1;
                    for (let r = 0; r < Math.min(15, rows.length); r++) {
                        const rowStr = rows[r].map(c => String(c || '').toLowerCase()).join(' ');
                        if ((rowStr.includes('сорт') || rowStr.includes('variety') || rowStr.includes('наименован')) &&
                            (rowStr.includes('пач') || rowStr.includes('pack') || rowStr.includes('кол'))) {
                            headerRowIdx = r;
                            break;
                        }
                    }

                    // Если в первом листе нет таблицы сортов, но удалось разобрать лист "По коробкам" — сгруппируем из него
                    let parsedItems = [];

                    if (headerRowIdx >= 0) {
                        const hdr = rows[headerRowIdx];
                        const colName = findColIdx(hdr, ['сорт', 'variety', 'наименован']);
                        const colCat = findColIdx(hdr, ['тип', 'вид', 'катег', 'type']);
                        const colSize = findColIdx(hdr, ['ростовк', 'размер', 'см', 'size', 'sm']);
                        const colPacks = findColIdx(hdr, ['пачек', 'пач', 'pack']);
                        const colPcs = findColIdx(hdr, ['шт./пач', 'шт. в пач', 'шт/пач', 'pcs']);
                        const colPrice = findColIdx(hdr, ['цена', 'price']);

                        // Попытка вытащить количество коробок из заголовка или строки ИТОГО, если не было листа коробок
                        if (detectedTotalBoxes === 0) {
                            for (let r = 0; r < rows.length; r++) {
                                const line = rows[r].join(' ');
                                const mBox = line.match(/(\d+)\s*короб/i);
                                if (mBox) {
                                    detectedTotalBoxes = parseInt(mBox[1], 10) || 0;
                                    break;
                                }
                            }
                        }

                        for (let r = headerRowIdx + 1; r < rows.length; r++) {
                            const row = rows[r];
                            const firstCell = String(row[0] || '').toLowerCase().trim();
                            const nameVal = colName >= 0 ? String(row[colName] || '').trim() : '';
                            if (!nameVal || firstCell.includes('итого') || nameVal.toLowerCase().includes('всего по заказу') || nameVal.toLowerCase().includes('итого')) continue;

                            const packsVal = colPacks >= 0 ? (parseInt(row[colPacks], 10) || 0) : 0;
                            if (packsVal <= 0) continue;

                            const sizeVal = colSize >= 0 ? normalizeSize(row[colSize]) : '60 см';
                            const catVal = colCat >= 0 ? normalizeCategory(row[colCat]) : 'Одноголовая';
                            const pcsVal = colPcs >= 0 ? (parseInt(row[colPcs], 10) || (catVal === 'Одноголовая' ? 15 : 10)) : (catVal === 'Одноголовая' ? 15 : 10);
                            const priceVal = colPrice >= 0 ? (parseFloat(String(row[colPrice] || '').replace(',', '.')) || 0) : 0;

                            // Ищем совпадение на складе для привязки flowerId
                            const matchedFlower = flowers.find(f =>
                                f.name.trim().toLowerCase() === nameVal.toLowerCase() &&
                                normalizeSize(f.size) === sizeVal
                            ) || flowers.find(f => f.name.trim().toLowerCase() === nameVal.toLowerCase());

                            parsedItems.push({
                                flowerId: matchedFlower ? matchedFlower.id : ('IMP-' + Date.now() + '-' + r),
                                name: matchedFlower ? matchedFlower.name : nameVal,
                                category: catVal || (matchedFlower ? matchedFlower.category : 'Одноголовая'),
                                size: sizeVal,
                                pcsPerPack: pcsVal,
                                packs: packsVal,
                                price: priceVal,
                                currency: 'AMD'
                            });
                        }
                    } else if (parsedBoxPacking.length > 0) {
                        // Группируем по (сорт + тип + размер) из листа "По коробкам"
                        const grouped = {};
                        parsedBoxPacking.forEach(bp => {
                            const gKey = `${bp.name.toLowerCase()}_${bp.size}`;
                            if (!grouped[gKey]) {
                                const matchedFlower = flowers.find(f =>
                                    f.name.trim().toLowerCase() === bp.name.toLowerCase() &&
                                    normalizeSize(f.size) === bp.size
                                ) || flowers.find(f => f.name.trim().toLowerCase() === bp.name.toLowerCase());

                                grouped[gKey] = {
                                    flowerId: matchedFlower ? matchedFlower.id : ('IMP-' + Date.now() + '-' + Math.random().toString(36).substring(2, 6)),
                                    name: matchedFlower ? matchedFlower.name : bp.name,
                                    category: bp.category,
                                    size: bp.size,
                                    pcsPerPack: bp.pcsPerPack,
                                    packs: 0,
                                    price: 0,
                                    currency: 'AMD'
                                };
                            }
                            grouped[gKey].packs += bp.packs;
                        });
                        parsedItems = Object.values(grouped);
                    }

                    if (parsedItems.length === 0) {
                        alert('Не удалось найти позиции роз в этом Excel-файле. Проверьте наличие столбцов «Сорт», «Ростовка (см)» и «Пачек».');
                        e.target.value = '';
                        return;
                    }

                    // Открываем окно оформления продажи с загруженными позициями
                    activeOrderItems = parsedItems;
                    activeOrderBoxPacking = parsedBoxPacking.length > 0 ? parsedBoxPacking : null;
                    isOrderImportedFromExcel = true;

                    document.getElementById('editingOrderId').value = '';
                    document.getElementById('orderModalTitle').innerText = `📥 Импорт продажи из Excel (${parsedItems.length} поз.)`;
                    document.getElementById('orderStatusSelect').value = 'Новый';
                    document.getElementById('orderTotalBoxesInput').value = detectedTotalBoxes > 0 ? detectedTotalBoxes : '';

                    loadClientsIntoSelect('');
                    renderCheckoutItemsTable();
                    document.getElementById('saveOrderModal').classList.add('active');

                    const totalPacksLoaded = parsedItems.reduce((acc, i) => acc + i.packs, 0);
                    const totalPcsLoaded = parsedItems.reduce((acc, i) => acc + (i.packs * i.pcsPerPack), 0);
                    alert(`Успешно загружено из Excel:\n• Позиций: ${parsedItems.length}\n• Пачек: ${totalPacksLoaded}\n• Стеблей: ${totalPcsLoaded}${detectedTotalBoxes > 0 ? '\n• Коробок: ' + detectedTotalBoxes : ''}\n\nВыберите клиента — цены подставятся автоматически из его прайса.`);
                } catch (err) {
                    alert('Ошибка чтения Excel-файла: ' + err.message);
                }
                e.target.value = '';
            };
            reader.readAsArrayBuffer(file);
        };

    </script>
</body>
</html>
