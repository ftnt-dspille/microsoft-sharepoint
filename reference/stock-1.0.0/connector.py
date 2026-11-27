"""
  Copyright start
  Copyright (C) 2008 - 2022 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end
"""
# -----------------------------------------
# Microsoft Sharepoint
# -----------------------------------------

from .operations import operations, check_health_ex
from connectors.core.connector import Connector, get_logger, ConnectorError

logger = get_logger('microsoft-sharepoint')


class MSSharePoint(Connector):
    def execute(self, config, operation, params, **kwargs):
        try:
            config['connector_info'] = {"connector_name": self._info_json.get('name'),
                                        "connector_version": self._info_json.get('version')}
            logger.info('execute [{}]'.format(operation))
            operation = operations.get(operation)
            return operation(config, params)
        except Exception as err:
            logger.exception("An exception occurred [{}]".format(err))
            raise ConnectorError("An exception occurred [{}]".format(err))

    def check_health(self, config):
        logger.info('starting health check')
        config['connector_info'] = {"connector_name": self._info_json.get('name'),
                                    "connector_version": self._info_json.get('version')}
        check_health_ex(config)
        logger.info('completed health check no errors')
