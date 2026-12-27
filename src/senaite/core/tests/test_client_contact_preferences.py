from bika.lims import api
from plone.app.testing import TEST_USER_ID
from plone.app.testing import setRoles
from senaite.core.adapters.referencewidget.vocabularies import (
    ClientAwareReferenceWidgetVocabulary)
from senaite.core.browser.widgets.referencewidget_search import (
    ReferenceWidgetSearch)
from senaite.core.tests.base import BaseTestCase


class TestClientContactPreferences(BaseTestCase):

    def test_preference_widgets_only_list_client_contacts(self):
        setRoles(self.portal, TEST_USER_ID, ["Manager"])
        client = api.create(self.portal.clients, "Client", Name="Example",
                            ClientID="EXAMPLE")
        other = api.create(self.portal.clients, "Client", Name="Other",
                           ClientID="OTHER")
        contact = api.create(client, "Contact", firstname=u"First",
                             surname=u"Contact")
        api.create(other, "Contact", firstname=u"Other", surname=u"Contact")
        for name in ("PrimaryContact", "CCContacts"):
            field = client.getField(name)
            widget = field.widget
            query = widget.lookup("query", client, field)
            self.assertEqual(client.UID(), query["getParentUID"])
            self.assertTrue(query["is_active"])
            catalog = widget.lookup("catalog", client, field)
            self.request.form.update(query, catalog=catalog)
            vocabulary = ClientAwareReferenceWidgetVocabulary(
                client, self.request)
            self.assertEqual(client.UID(),
                             vocabulary.get_raw_query()["getParentUID"])
            search = ReferenceWidgetSearch(client, self.request)
            results = search.search_results()
            uids = [api.get_uid(b) for b in results]
            self.assertEqual([contact.UID()], uids)
