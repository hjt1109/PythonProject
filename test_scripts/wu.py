import logging

logging.basicConfig(
    level=logging.INFO,  # 👈 至少设置成 DEBUG
    format='%(asctime)s [%(levelname)s] %(message)s',
    datefmt='%Y-%m-%d %H:%M:%S'
)

logging.debug('<UNK>')
logging.info('<222NK>')