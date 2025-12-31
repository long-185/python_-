import random  # 生成随机数，用于模拟人类行为
import requests, re, json, time  # 发送HTTP请求，正则表达式，用于文本解析，JSON数据处理，时间控制
from openpyxl import Workbook  # Excel文件操作
from openpyxl.styles import Font, Alignment  # Excel样式设置

# 请求头
headers = {
    "accept": "text/html,application/xhtml+xml,application/xml;q=0.9,image/avif,image/webp,image/apng,*/*;q=0.8,application/signed-exchange;v=b3;q=0.7",
    "accept-language": "en,zh-CN;q=0.9,zh;q=0.8",
    "cache-control": "no-cache",
    "pragma": "no-cache",
    "priority": "u=0, i",
    "referer": "https://music.163.com/",
    "sec-ch-ua": "\"Not;A=Brand\";v=\"99\", \"Google Chrome\";v=\"139\", \"Chromium\";v=\"139\"",
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": "\"Windows\"",
    "sec-fetch-dest": "iframe",
    "sec-fetch-mode": "navigate",
    "sec-fetch-site": "same-origin",
    "upgrade-insecure-requests": "1",
    "user-agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/139.0.0.0 Safari/537.36"
}
# 用户登录凭证和会话信息
cookies = {
    "WEVNSM": "1.0.0",
    "_iuqxldmzr_": "32",
    "vinfo_n_f_l_n3": "261715decf33d33e.1.0.1736850434976.0.1736851739933",
    "NMTID": "00OzW3NCCCdnc0Q2Et1kjSeg5auN4oAAAGV5V1Nvg",
    "_ntes_nnid": "65b5b2cdac522f44c73429c2bdb18f11,1743309852218",
    "_ntes_nuid": "65b5b2cdac522f44c73429c2bdb18f11",
    "WNMCID": "qqnilx.1743309853280.01.0",
    "ntes_utid": "tid._.R66Ycki3IGZFV0QUAVODI%252FxyZrZ915M3._.0",
    "__snaker__id": "rjlghgWPP0PRp8jU",
    "sDeviceId": "YD-utGe0foeg%2BxFUlFVUFPGZuwzc7N4h9Jy",
    "WM_TID": "9mYKxI9hke5EQQERAUaDNvgmMqcpmkIj",
    "__remember_me": "true",
    "P_INFO": "19381822709|1743309979|1|music|00&99|null&null&null#guz&522700#10#0|&0||19381822709",
    "MUSIC_U": "00FE0E4F9784A1B334C2CACF0D0CFA0ABDF6CF624BF42D60AEB195439FD421E12E25F0B2D8D9FFC9DA65DA1EBFD5975A51E6213D2AE0D3DA70C8575339BE5709FA5835A491F8A0484B55D73C9B8DEAEBF45FEF1201A763E4D8C027B5C0F69CA1CF9DF594221D67496A07F65E3B3F906F3110CEF2B571A67FD9440FF0EE502E1A9D3485D42EB05061413F8C96C31CC1CF074180DBF60AD93B3A9EAFC5E903E195B46C74668619D77DCD08E6FAC22B43060CE5A974059336AE6F163F528FEDFFF94E926D0B03E1F9B35F09E33A050224E28BF1DECC92E7D152BE43D4FA5FFDF323DA06706B54F812C3145F195287D7A8314B1A93A049ABD6079985E520E00FB7078B80F24670DA1DEF6EACC3C7E8805DA89D984B84DB35B56EC4B92B78E008CFE58A21B51B5E75F634F584772842E960BFD53DF40590345D53E925AD9126ECBB2136E3B3040A8642463550B0BDE3F87C2CEF13C91B44A7536F83094FE1A9F6590F0E",
    "ntes_kaola_ad": "1",
    "__root_domain_v": ".163.com",
    "_qddaz": "QD.697765369210860",
    "__csrf": "e7d4ae60759ae09b2898cec34768dbb4",
    "Hm_lvt_1483fb4774c02a30ffa6f0e2945e9b70": "1767070086",
    "HMACCOUNT": "019FEA16111CA6EE",
    "JSESSIONID-WYYY": "porlCzieW0%2BT5otee4r2dHFWY8%2F%5CJUFpfRhTEBUgYCqOONgfqEO6nfqTpYhKDo7h3oVxdBgeRdoY4IoStShJx4na9RYuEtK1Ar2mrB9HDxz%2BKAeojdUv8RMMzlqtqruiVtpBhIkQKhb%2FYMJoTnos6hkiKhQpraz%5CdJUb101fKjq54Snh%3A1767071886387",
    "WM_NI": "xKLLrLGJk0ZeWJgNVS9CMhp%2FC9WqnoGI%2BOv792R8mmrLWFss%2FXq7Jt%2FBSekk4HWfEzJ8skHrTCuKrkOz1WeASFZRqqHL0xlECmJ11PpD2VUxni1d6lWQH%2FguJp7jqMY7emM%3D",
    "WM_NIKE": "9ca17ae2e6ffcda170e2e6ee95ea6f85eab789f27f87868fb3d54f969f8fadcb62aaa6a689b174bbac899bcd2af0fea7c3b92abc9584adf1488596a5d1d96f9596a9afd559fb9d8389f32581e79992ed658597e5b0f53dfbee9ed9f067b29499a7f279ed88bfd8c980ed9e9d86ea61f8989987c8728ae8bd8ccb7a989dbbacf1618da6ffb8e84b919a96b3f47b8c940099ef4f81b386d2b45cb49cfeb7d874aeb7ff85b568958f88d0e67f8ab0f98bf4479be9ab8ed037e2a3",
    "Hm_lpvt_1483fb4774c02a30ffa6f0e2945e9b70": "1767070597"
}

# 发送请求(访问网易云音乐排行榜页面)
url = "https://music.163.com/discover/toplist"
response = requests.get(url, headers=headers, cookies=cookies)

# 数据提取
xx = re.sub(r'\s', '', response.text)  # 移除所有空白字符
xs = re.findall(r'<textareaid="song-list-pre-data"style="display:none;">(.*?)</textarea>', xx)[0]
# 使用正则表达式找到包含歌曲数据的textarea标签
# 数据以JSON格式存储在标签中

# 数据解析
song_list = json.loads(xs)  # 将JSON字符串转换为Python对象


try:
    for index, song in enumerate(song_list, 1):
        rank = index

        song_name = song.get('name', '')

        duration_ms = song.get('duration', 0)
        minutes = duration_ms // 60000
        seconds = (duration_ms % 60000) // 1000
        duration = f"{minutes}:{seconds:02d}"

        artists = song.get('artists', [])
        artist_names = '/'.join([artist.get('name', '') for artist in artists])

        album_name = song.get('album', {}).get('name', '')

        song_id = song.get('id', '')

        print(f"排名: {rank}")
        print(f"歌名: {song_name}")
        print(f"歌手: {artist_names}")
        print(f"时长: {duration}")
        print(f"专辑: {album_name}")
        print(f"歌曲ID: {song_id}")
        print("-" * 50)
        time.sleep(random.randint(1, 3))
except Exception as e:
    print(f"Error: {e}")


def extract_song_info(song_list):

    songs_data = []

    for index, song in enumerate(song_list, 1):
        artists = song.get('artists', [])
        artist_names = '/'.join([artist.get('name', '') for artist in artists])

        duration_ms = song.get('duration', 0)
        minutes = duration_ms // 60000
        seconds = (duration_ms % 60000) // 1000

        song_info = {
            "排名": index,
            "歌名": song.get('name', ''),
            "歌手": artist_names,
            "时长": f"{minutes}:{seconds:02d}",
            "时长(毫秒)": duration_ms,
            "专辑": song.get('album', {}).get('name', ''),
            "歌曲ID": song.get('id', ''),
            "专辑ID": song.get('album', {}).get('id', ''),
            "专辑封面": song.get('album', {}).get('picUrl', ''),
            "别名": song.get('alias', []),
            "发布状态": song.get('status', '')
        }
        songs_data.append(song_info)

    return songs_data


songs_data = extract_song_info(song_list)

def save_to_excel(data, filename="netease_toplist_songs.xlsx"):
    wb = Workbook()
    ws = wb.active
    ws.title = "网易云音乐排行榜"

    headers = ['排名', '歌名', '歌手', '时长', '专辑', '歌曲ID', '专辑ID', '时长(毫秒)', '发布状态']

    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=1, column=col, value=header)
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal='center')

    for row, song in enumerate(data, 2):
        ws.cell(row=row, column=1, value=song['排名'])
        ws.cell(row=row, column=2, value=song['歌名'])
        ws.cell(row=row, column=3, value=song['歌手'])
        ws.cell(row=row, column=4, value=song['时长'])
        ws.cell(row=row, column=5, value=song['专辑'])
        ws.cell(row=row, column=6, value=song['歌曲ID'])
        ws.cell(row=row, column=7, value=song['专辑ID'])
        ws.cell(row=row, column=8, value=song['时长(毫秒)'])
        ws.cell(row=row, column=9, value=song['发布状态'])

    for column in ws.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        ws.column_dimensions[column_letter].width = adjusted_width

    wb.save(filename)
    print(f"数据已保存到 {filename}")

    print(f"文件大小: {len(data)} 条记录")
    print(f"文件路径: {filename}")

save_to_excel(songs_data)