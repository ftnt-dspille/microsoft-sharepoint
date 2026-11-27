"""
  Copyright start
  Copyright (C) 2008 - 2022 Fortinet Inc.
  All rights reserved.
  FORTINET CONFIDENTIAL & FORTINET PROPRIETARY SOURCE CODE
  Copyright end
"""
import time
from os.path import join
from requests import request, post, exceptions as req_exceptions
from connectors.core.connector import get_logger, ConnectorError
from integrations.crudhub import make_request
from django.conf import settings
from connectors.core.utils import update_connnector_config

try:
    from integrations.crudhub import download_file_from_cyops
except:
    from connectors.cyops_utilities.builtins import download_file_from_cyops

logger = get_logger('microsoft-sharepoint')


class Sharepoint(object):
    def __init__(self, config):
        self.site_url = config.get('site')
        if self.site_url[:7] != 'http://' and self.site_url[:8] != 'https://':
            self.site_url = 'https://{0}'.format(str(self.site_url))
        self.tenant = self.site_url.split('/')[2]
        self.client_id = config.get('client_id') + '@' + config.get('tenant_id')
        self.client_secret = config.get('client_secret')
        self.tenant_id = config.get('tenant_id')
        self.grant_type = "client_credentials"
        self.token = config.get("access_token")
        self.token_expires_on = config.get("expires_on", 0)
        self.connector_info = config.get("connector_info")
        self.verify = config.get("verify_ssl")

        if self.token_expires_on < time.time() or self.token is None:
            self.generate_token(config)

            update_connnector_config(connector_name=self.connector_info.get("connector_name"),
                                     version=self.connector_info.get("connector_version"),
                                     updated_config=config,
                                     configId=config.get("config_id"))

    def generate_token(self, config):
        headers = {'Content-Type': 'application/x-www-form-urlencoded'}
        endpoint = "https://accounts.accesscontrol.windows.net/{0}/tokens/OAuth/2".format(self.tenant_id)
        payload = {
            'client_id': self.client_id,
            'grant_type': self.grant_type,
            'client_secret': self.client_secret,
            'resource': '00000003-0000-0ff1-ce00-000000000000/{0}@{1}'.format(self.tenant, self.tenant_id)}
        response = self.make_rest_call("POST", endpoint, data=payload, headers=headers).json()

        config['access_token'] = self.token = response['access_token']
        config['expires_on'] = self.token_expires_on = response['expires_on']

    def from_cyops_download_file(self, iri):
        try:
            iri_type = 'attachment'
            if not iri.startswith('/api/3/'):
                iri = '/api/3/attachments/' + iri
            elif iri.startswith('/api/3/files'):
                iri_type = 'file'

            if iri_type == 'attachment':
                attachment_data = make_request(iri, 'GET')
                logger.info(attachment_data)
                file_iri = attachment_data['file']['@id']
                file_name = attachment_data['file']['filename']
                logger.info('file id = {0}, file_name = {1}'.format(file_iri, file_name))
                file_path = join('/tmp', download_file_from_cyops(file_iri)['cyops_file_path'])
                logger.info(file_path)
            else:
                file_iri = iri
                file_download_response = download_file_from_cyops(file_iri)
                file_name = file_download_response['filename']
                file_path = join('/tmp', file_download_response['cyops_file_path'])

            with open(file_path, 'rb') as attachment:
                file_data = attachment.read()
            return file_data, file_name
        except Exception as err:
            logger.exception(str(err))
            raise ConnectorError(str(err))

    def _upload_file_to_cyops(self, file_name, file_content, file_type):
        try:
            # Conditional import based on the FortiSOAR version.
            try:
                from integrations.crudhub import make_file_upload_request
                response = make_file_upload_request(file_name, file_content, 'application/octet-stream')

            except:
                from cshmac.requests import HmacAuth
                from integrations.crudhub import maybe_json_or_raise

                url = settings.CRUD_HUB_URL + '/api/3/files'
                auth = HmacAuth(url, 'POST', settings.APPLIANCE_PUBLIC_KEY,
                                settings.APPLIANCE_PRIVATE_KEY,
                                settings.APPLIANCE_PUBLIC_KEY.encode('utf-8'))
                files = {'file': (file_name, file_content, file_type, {'Expire': 0})}
                response = post(url, auth=auth, files=files, verify=False)
                response = maybe_json_or_raise(response)

            logger.info('File upload complete {0}'.format(str(response)))
            file_id = response['@id']
            file_description = 'Downloaded from Microsoft Sharepoint using the connector.'
            attach_response = make_request('/api/3/attachments', 'POST',
                                           {'name': file_name, 'file': file_id, 'description': file_description})
            logger.info('attach file complete: {0}'.format(attach_response))
            return attach_response
        except Exception as err:
            logger.exception('An exception occurred {0}'.format(str(err)))
            raise ConnectorError('An exception occurred {0}'.format(str(err)))

    def _create_cyops_attachment(self, file_name, content):
        attachment_name = file_name
        file_resp = self._upload_file_to_cyops(attachment_name, content, 'application/octet-stream')
        return file_resp

    def check_in(self, sp_file_path, comment):
        endpoint = self.site_url + "/_api/web/GetFileByServerRelativeUrl(\'{0}\')/CheckIn(comment='{1}', checkintype=2)"\
            .format(sp_file_path, comment)
        headers = {'Content-Type': 'application/json; odata=verbose',
                   'accept': 'application/json; odata=verbose',
                   'Authorization': 'Bearer {0}'.format(self.token)
                   }

        response = self.make_rest_call("POST", endpoint, headers=headers)
        return response

    def check_out(self, sp_file_path):
        endpoint = self.site_url + "/_api/web/GetFileByServerRelativeUrl('{0}')/CheckOut()" .format(sp_file_path)
        headers = {'Content-Type': 'application/json; odata=verbose',
                   'accept': 'application/json; odata=verbose',
                   'Authorization': 'Bearer {0}'.format(self.token)
                   }
        response = self.make_rest_call("POST", endpoint, headers=headers)
        return response

    def make_rest_call(self, method, url, params=None, data=None, headers=None):
        """Common handler for all HTTP requests."""
        try:
            logger.debug('Making API call with url {0}'.format(url))
            response = request(method=method, url=url, data=data, headers=headers, params=params, verify=self.verify)

            if response.status_code != 200 and response.status_code != 204:
                err_msg = "Status Code: {0} Details: {1}".format(response.status_code, response.text)
                raise ConnectorError(err_msg)
            else:
                return response

        except req_exceptions.SSLError:
            logger.error('An SSL error occurred')
            raise ConnectorError('An SSL error occurred')
        except req_exceptions.ConnectionError:
            logger.error('A connection error occurred')
            raise ConnectorError('A connection error occurred')
        except req_exceptions.Timeout:
            logger.error('The request timed out')
            raise ConnectorError('The request timed out')
        except req_exceptions.RequestException:
            logger.error('There was an error while handling the request')
            raise ConnectorError('There was an error while handling the request')
        except Exception as e:
            logger.error(e)
            raise ConnectorError(e)


# utilities
def str_to_list(input_str):
    if isinstance(input_str, str) and len(input_str) > 0:
        return [x.strip() for x in input_str.split(',')]
    elif isinstance(input_str, list):
        return input_str
    else:
        return []


def get_list(config, params):
    sp = Sharepoint(config)
    headers = {'Content-Type': 'application/json; odata=verbose',
               'accept': 'application/json; odata=nometadata',
               "Authorization": 'Bearer {0}'.format(sp.token)
               }
    list_tile = params.get('list_title')
    if list_tile:
        endpoint = sp.site_url + "/_api/web/lists/GetByTitle('{0}')".format(params.get('list_title'))
    else:
        endpoint = sp.site_url + "/_api/web/lists"
    response = sp.make_rest_call("GET", endpoint, headers=headers).json()
    return response


def upload_file(config, params):
    sp = Sharepoint(config)

    file_content, file_name = sp.from_cyops_download_file(params.get('attachment_id'))

    endpoint = sp.site_url + "/_api/web/GetFolderByServerRelativeUrl('{0}')/Files/add(url='{1}',overwrite=true)" \
        .format(params.get('folder_url'), file_name)

    headers = {'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document;'
                               'application/vnd.ms-excel',
               'accept': 'application/json; odata=verbose',
               'Authorization': 'Bearer {0}'.format(sp.token)
               }

    upload_result = sp.make_rest_call("POST", endpoint, headers=headers, data=file_content)
    return {"result": "File successfully uploaded to the Microsoft Sharepoint."}


def edit_file(config, params):
    sp = Sharepoint(config)
    comment = params.get("comment")
    sp_file_path = '{0}/{1}'.format(params.get("folder_url"), params.get("file_name"))
    if not sp_file_path.startswith("/sites"):
        sp_file_path = "{0}{1}".format(sp.site_url, sp_file_path)
    sp.check_out(sp_file_path)
    endpoint = sp.site_url + "/_api/web/GetFileByServerRelativeUrl('{0}')/$value".format(sp_file_path)
    data = params.get("file_content")
    headers = {
        'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
        'Authorization': 'Bearer {0}'.format(sp.token),
        'X-HTTP-Method': 'PUT',
        'content-length': str(data.__len__()),
        'If-Match': '*'}
    upload_result = sp.make_rest_call("POST", endpoint, headers=headers, data=data)
    sp.check_in(sp_file_path, comment)
    return {"result": "Successfully updated the content of {0}".format(params.get("file_name"))}


def read_file_content(config, params):
    sp = Sharepoint(config)
    file_name = params.get('file_name')
    endpoint = sp.site_url + "/_api/web/GetFolderByServerRelativeUrl('{0}')/Files('{1}')/$value" \
        .format(params.get('folder_url'), file_name)
    headers = {'Authorization': 'Bearer {0}'.format(sp.token),
               'Content-Type': 'application/json; odata=verbose',
               'accept': 'application/json; odata=verbose'}

    resp = sp.make_rest_call("GET", endpoint, headers=headers)
    file_content = resp.content
    attachment_response = sp._create_cyops_attachment(file_name, file_content)
    return attachment_response


def delete_file(config, params):
    sp = Sharepoint(config)
    file_path = "{0}/{1}".format(params.get("folder_url"), params.get("file_name"))
    endpoint = sp.site_url + "/_api/web/GetFileByServerRelativeUrl('{0}')".format(file_path)
    headers = {
        'Authorization': 'Bearer {0}'.format(sp.token),
        'Content-Type': 'application/json; odata=verbose',
        'accept': 'application/json; odata=verbose',
        'X-HTTP-Method': "DELETE",
        'IF-MATCH': '*'
    }
    response = sp.make_rest_call("POST", endpoint, headers=headers)
    return {"result": "File successfully deleted from Microsoft Sharepoint."}


def get_folder_file_list(config, params):
    try:
        sp = Sharepoint(config)
        # this call will get you three folders deep listing of files
        endpoint = sp.site_url + "/_api/web/GetFolderByServerRelativeUrl('{0}')?" \
                                 "$expand=Files,Folders/Files,Folders/Folders/Files".format(params.get('folder_url'))
        headers = {'Authorization': 'Bearer {0}'.format(sp.token),
                   'Content-Type': 'application/json; odata=verbose',
                   'accept': 'application/json; odata=nometadata'}

        resp = sp.make_rest_call("GET", endpoint, headers=headers)
        return resp.json()

    except Exception as e:
        logger.error(e)
        raise ConnectorError(e)


def check_health_ex(config):
    try:
        sp = get_list(config, {})
        return True
    except Exception as e:
        logger.error(e)
        raise ConnectorError(e)


operations = {
    "get_list": get_list,
    "upload_file": upload_file,
    "get_folder_file_list": get_folder_file_list,
    "read_file_content": read_file_content,
    "edit_file": edit_file,
    "delete_file": delete_file
}
