import ast
import time

from typing import List

import requests
from requests import Session

from selenium import webdriver
from selenium.webdriver.chrome.options import Options

import pandas as pd

QUERY = 'пальто из натуральной шерсти'

HEADERS = {
    'User-Agent': (
        'Mozilla/5.0 (Windows NT 10.0; Win64; x64) '
        'AppleWebKit/537.36 (KHTML, like Gecko) '
        'Chrome/120.0.0.0 Safari/537.36'
    ),
    'Accept': 'application/json, text/plain, */*',
    'Accept-Language': 'ru-RU,ru;q=0.9',
    'Referer': 'https://www.wildberries.ru/',
    'Origin': 'https://www.wildberries.ru',
}


class CreatorSession:
    """Берем куки с помощью selenium"""
    def __init__(self) -> None:
        self.options = Options()
        self.options.add_argument('--disable-blink-features=AutomationControlled')
        self.options.add_argument('--start-maximized')

    def _get_cookies(self) -> List[dict]:
        """Открываем WB в браузере и забираем cookies для req"""
        browser = webdriver.Chrome(options=self.options)
        browser.get('https://www.wildberries.ru/')
        time.sleep(6)

        cookies = browser.get_cookies()
        browser.quit()

        return cookies

    def create_session(self) -> Session:
        session = requests.Session()

        for cookie in self._get_cookies():
            session.cookies.set(
                cookie['name'],
                cookie['value'],
                domain=cookie.get('domain'),
                path=cookie.get('path'),
            )

        session.headers.update(HEADERS)

        return session


class WBCardParser:
    def __init__(self, session: Session) -> None:
        self.session = session

    def get_card(self, wb_id: int) -> dict:
        """Получаем данные карточки товара по wb_id с доступного basket сервера"""
        vol = str(wb_id)[:4]
        part = str(wb_id)[:6]

        detail_url = (
            'https://www.wildberries.ru/__internal/u-card/cards/v4/detail?appType=1&curr=rub&'
            f'dest=-3339991&spp=30&hide_vflags=4294967296&hide_dtype=9&ab_testing=false&lang=ru&nm={wb_id}'
        )

        try:
            r_detail = self.session.get(detail_url, timeout=15)
            r_detail.raise_for_status()
        except requests.RequestException:
            return {}

        for basket in range(1, 38):
            basket_num = str(basket).zfill(2)
            card_url = f'https://basket-{basket_num}.wbbasket.ru/vol{vol}/part{part}/{wb_id}/info/ru/card.json'

            try:
                r_card = self.session.get(card_url, timeout=10)
                if r_card.status_code == 200:
                    print(f'Найдено в basket-{basket_num}')
                    return {
                        'basket_num': basket_num,
                        'card': r_card.json(),
                        'detail': r_detail.json(),
                    }

            except requests.RequestException:
                print(f'basket-{basket_num} недоступен')
                continue

        return {}


class WBImageBuilder:
    """Собирает картинки"""
    @staticmethod
    def link_creator(wb_id: int, basket: str, pics: int):
        vol = str(wb_id)[:4]
        part = str(wb_id)[:6]

        return [
            f'https://basket-{basket}.wbbasket.ru/'
            f'vol{vol}/part{part}/{wb_id}/images/big/{i}.webp'
            for i in range(1, pics + 1)
        ]


class WBExporterPandas:
    """Класс для добавления данных в execl"""
    def __init__(self):
        self.products_list: List[dict] = []

    def add_product(self, product_data: dict, img_links: List[str]):
        product_data['images'] = ', '.join(img_links)
        self.products_list.append(product_data)

    def save(self, filename: str = 'wb.xlsx'):
        df = pd.DataFrame(self.products_list)
        df.to_excel(filename, index=False)


class ParserWB:
    """Основной парсер"""
    def __init__(self) -> None:
        self.session = CreatorSession().create_session()
        self.card_parser = WBCardParser(self.session)
        self.img_builder = WBImageBuilder()
        self.exporter = WBExporterPandas()

    def parse_list_wb(self):
        url = 'https://www.wildberries.ru/__internal/u-search/exactmatch/ru/common/v18/search'

        params = {
            'query': QUERY,
            'page': 0,
            'resultset': 'catalog',
            'sort': 'popular',
            'dest': -3339991,
            'curr': 'rub',
            'lang': 'ru',
            'appType': 1,
            'spp': 30,
        }

        limit = 0
        while limit <= 500:
            r = self.session.get(url, params=params, timeout=15)

            if r.status_code != 200:
                print('ERROR')
                break

            data = r.json()

            products = data.get('products', [])
            if not products:
                print('END')
                break

            for p in products:
                wb_id = p.get('id')

                card_data = self.card_parser.get_card(wb_id)
                if not card_data:
                    continue

                basket = card_data['basket_num']
                card = card_data['card']
                detail = card_data['detail']

                img_links = self.img_builder.link_creator(
                    wb_id, basket, detail.get('products')[0].get('pics')
                )

                # Собираем словарь с нужными данными
                product_dict = {
                    'articul': card.get('nm_id'),
                    'link_tovar': f'https://www.wildberries.ru/catalog/{card.get("nm_id")}/detail.aspx',
                    'name': card.get('imt_name'),
                    'price': next(
                        (
                            size['price']['product']
                            for size in detail.get('products', [])[0].get('sizes', [])
                            if 'price' in size
                        ),
                        None
                    ),
                    'description': card.get('description'),
                    'character': card.get('options'),
                    'seller_name': card.get('selling').get('brand_name') if card.get('selling') else None,
                    'seller_link': f'https://www.wildberries.ru/seller/{card.get("selling").get("supplier_id")}' if card.get('selling') else None,
                    'sizes_list': [size['name'] for size in detail.get('products', [{}])[0].get('sizes', [])],
                    'total_qty': sum(
                        stock.get('qty', 0)
                        for size in detail.get('products', [{}])[0].get('sizes', [])
                        for stock in size.get('stocks', [])
                    ),
                    'rating': detail.get('products')[0].get('reviewRating'),
                    'feedbacks': detail.get('products')[0].get('feedbacks'),
                }

                self.exporter.add_product(product_dict, img_links)
                limit += 1

            self.exporter.save('wildberries.xlsx')
            params['page'] += 1
            time.sleep(1)


class FilterXLSX:
    """Фильтр на Россию"""
    @staticmethod
    def filter_x() -> None:
        df = pd.read_excel('wildberries.xlsx')

        def has_russia(character_str):
            try:
                char_list = ast.literal_eval(character_str)

                for item in char_list:
                    if (isinstance(item, dict) and
                            item.get('name') == 'Страна производства' and
                            item.get('value') == 'Россия'):
                        return True
                return False
            except:
                return False

        df_with_russia = df[df['character'].apply(has_russia)]
        df_with_russia.to_excel('russia.xlsx')

if __name__ == '__main__':
    ParserWB().parse_list_wb()
    FilterXLSX.filter_x()


