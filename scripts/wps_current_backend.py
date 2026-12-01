"""Boot the single retained WPS candidate, including its existing native router."""
from pathlib import Path
import json
import os
import sys
import logging
import time

repo = Path(__file__).resolve().parents[1]
current = json.loads((repo / 'config/wps-current-runtime.json').read_text(encoding='utf-8'))
source = repo / current['candidateRoot']
manifest = json.loads((repo / current['manifest']).read_text(encoding='utf-8'))
state = json.loads((repo / current['stateRecord']).read_text(encoding='utf-8'))
# Reuse the recorded configuration in place. Do not copy credentials or ledgers.
os.environ['EXCEL_BRO_CONFIG_DIR'] = state['dataRoot']
os.environ['CLAUDE_AGENT_SDK_STATE_DIR'] = state['sdkRoot']
os.environ['PYTHONDONTWRITEBYTECODE'] = '1'
os.environ.pop('EXCEL_BRO_CAPABILITIES_PATH', None)
sys.path.insert(0, str(source))
os.chdir(source)

if __name__ == '__main__':
    card_version = None
    if current.get('recoveryCardEnabled'):
        from server.app.wps_recovery_card import WpsRecoveryCard
        WpsRecoveryCard.verified_binary(RuntimeError)
        os.environ['EXCEL_BRO_WPS_RECOVERY_CARD'] = '1'
        card_version = WpsRecoveryCard.expected
    if sys.argv[1:] == ['--check']:
        print(json.dumps({'recoveryCardVersion': card_version}))
        sys.exit(0)
    import uvicorn
    class UTCFormatter(logging.Formatter):
        converter = time.gmtime
    directory = repo / 'outputs/wps-current-runtime'
    directory.mkdir(exist_ok=True, parents=True)
    handler = logging.FileHandler(directory / 'backend.log', encoding='utf-8')
    handler.setFormatter(UTCFormatter('%(asctime)s.%(msecs)03dZ %(levelname)s %(name)s %(message)s',
                                     datefmt='%Y-%m-%dT%H:%M:%S'))
    logging.basicConfig(level=logging.INFO, handlers=[handler, logging.StreamHandler()])
    from server.app.main import app
    @app.get('/api/wps/runtime-info')
    def runtime_info():
        return {'status':'ok','treeSha256':manifest['treeSha256'],'nativeSessionPort':8765,
                'recoveryCardVersion':card_version}
    logging.info('wps_current_runtime treeSha256=%s nativeSessionPort=8765',manifest['treeSha256'])
    uvicorn.run(app, host='127.0.0.1', port=8765, loop='asyncio', workers=1, log_config=None)
