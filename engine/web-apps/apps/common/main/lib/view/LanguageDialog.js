/*
 * (c) Copyright Ascensio System SIA 2010-2024
 *
 * This program is a free software product. You can redistribute it and/or
 * modify it under the terms of the GNU Affero General Public License (AGPL)
 * version 3 as published by the Free Software Foundation. In accordance with
 * Section 7(a) of the GNU AGPL its Section 15 shall be amended to the effect
 * that Ascensio System SIA expressly excludes the warranty of non-infringement
 * of any third-party rights.
 *
 * This program is distributed WITHOUT ANY WARRANTY; without even the implied
 * warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR  PURPOSE. For
 * details, see the GNU AGPL at: http://www.gnu.org/licenses/agpl-3.0.html
 *
 * The  interactive user interfaces in modified source and object code versions
 * of the Program must display Appropriate Legal Notices, as required under
 * Section 5 of the GNU AGPL version 3.
 *
 * All the Product's GUI elements, including illustrations and icon sets, as
 * well as technical writing content are licensed under the terms of the
 * Creative Commons Attribution-ShareAlike 4.0 International. See the License
 * terms at http://creativecommons.org/licenses/by-sa/4.0/legalcode
 *
 */

/**
 *  LanguageDialog.js
 *
 *  Created on 04/25/2017
 *
 */

if (Common === undefined)
    var Common = {};

define([], function () { 'use strict';

    Common.Views.LanguageDialog = Common.UI.Window.extend(_.extend({

    options: {
        header: false,
        width: 350,
        cls: 'modal-dlg',
        buttons: ['ok', 'cancel']
    },

    template:   '<div class="box">' +
        '<div class="input-row">' +
        '<label><%= label %></label>' +
        '</div>' +
        '<div class="input-row" id="id-document-language">' +
        '</div>' +
        '<div class="input-row" id="id-apply-all-languages"></div>' +
        '<div class="input-row" style="height: auto; margin-top: 10px;">' +
        '<label class="light language-scope" aria-live="polite" style="white-space: normal;"><%= scope %></label>' +
        '</div>' +
        '</div>',

    initialize : function(options) {
        _.extend(this.options, options || {}, {
            label: this.labelSelect,
            scope: this.textScope
        });
        this.options.tpl = _.template(this.template)(this.options);

        Common.UI.Window.prototype.initialize.call(this, this.options);
    },

    render: function() {
        Common.UI.Window.prototype.render.call(this);

        var $window = this.getChild();
        $window.find('.dlg-btn').on('click', _.bind(this.onBtnClick, this));

        var lckey = "app-settings-recent-langs";
        this.cmbLanguage = new Common.UI.ComboBoxRecent({
            el: $window.find('#id-document-language'),
            cls: 'input-group-nr',
            menuCls: 'shifted-right',
            menuStyle: 'min-width: 318px; max-height: 285px;',
            editable: false,
            recent: {
                count: Common.Utils.InternalSettings.get(lckey + "-count") || 5,
                offset: Common.Utils.InternalSettings.get(lckey + "-offset") || 0,
                key: lckey,
                valueField: 'value'
            },
            template: _.template([
                '<span class="input-group combobox <%= cls %> combo-langs" id="<%= id %>" style="<%= style %>">',
                    '<input type="text" class="form-control">',
                    '<svg class="icon uni-scale input-icon spellcheck-lang"><use href="#btn-ic-docspell"></use></svg>',
                    '<button type="button" class="btn btn-default dropdown-toggle" data-toggle="dropdown">',
                        '<span class="caret" />',
                    '</button>',
                    '<ul class="dropdown-menu <%= menuCls %>" style="<%= menuStyle %>" role="menu">',
                    '</ul>',
                '</span>'
            ].join('')),
            itemTemplate: _.template([
                '<li id="<%= id %>" data-value="<%= value %>">',
                    '<a tabindex="-1" type="menuitem" langval="<%= value %>">',
                        '<div>',
                            '<svg class="icon uni-scale<% if (spellcheck) { %> spellcheck-lang<% } %>"><% if (spellcheck) { %><use href="#btn-ic-docspell"></use><% } %></svg>',
                            '<%= displayValue %>',
                        '</div>',
                        '<label style="opacity: 0.6"><%= displayValueEn %></label>',
                    '</a>',
                '</li>'].join('')),
            data: this.options.languages,
            takeFocusOnClose: true,
            search: true,
            searchFields: ['displayValue', 'displayValueEn'],
            scrollAlwaysVisible: true
        });

        if (this.cmbLanguage.scroller) this.cmbLanguage.scroller.update({alwaysVisibleY: true});
        this.cmbLanguage.on('selected', _.bind(this.onLangSelect, this));
        var langname = Common.util.LanguageInfo.getLocalLanguageName(this.options.current);
        this.cmbLanguage.setValue(langname[0], langname[1]);
        this.onLangSelect(this.cmbLanguage, this.cmbLanguage.getSelectedRecord());

        var me = this;
        this.applyAll = new Common.UI.CheckBox({
            el: $window.find('#id-apply-all-languages'),
            labelText: this.textApplyAll,
            checked: false
        });
        this.applyAll.on('change', function(box) {
            $window.find('.language-scope').text(box.isChecked() ? me.textReplaceLanguages : me.textScope);
        });
        setTimeout(function(){
            me.cmbLanguage.focus();
        }, 100);
    },

    getFocusedComponents: function() {
        return [this.cmbLanguage, this.applyAll].concat(this.getFooterButtons());
    },

    getDefaultFocusableComponent: function () {
        return this.cmbLanguage;
    },

    close: function(suppressevent) {
        var $window = this.getChild();
        if (!$window.find('.combobox.open').length) {
            Common.UI.Window.prototype.close.call(this, arguments);
        }
    },

    onBtnClick: function(event) {
        this.submitLanguage(event.currentTarget.attributes['result'].value);
    },

    submitLanguage: function(result) {
        if (this.options.handler) {
            var accepted = this.options.handler.call(this, result, this.cmbLanguage.getValue(), this.applyAll.isChecked());
            if (accepted === false || accepted === null) {
                this.getChild().find('.language-scope').text(accepted === false ? this.textLanguageLocked : this.textLanguageFailed);
                return;
            }
        }
        this.close();
    },

    onLangSelect: function(cmb, rec, e) {
        cmb.$el.find('.input-icon').toggleClass('spellcheck-lang', rec && rec.spellcheck);
        cmb._input.css(Common.UI.isRTL() ? 'padding-right' : 'padding-left', rec && rec.spellcheck ? 25 : 3);
    },

    onPrimary: function() {
        this.submitLanguage('ok');
        return false;
    },

    textApplyAll: 'Apply to all text',
    textReplaceLanguages: 'This replaces existing language assignments throughout the text.',
    textLanguageFailed: 'The language could not be changed.',
    textLanguageLocked: 'The language cannot be changed for protected text.',
    labelSelect     : 'Select document language',
    textScope       : 'Applies to new text and to text without a language of its own. To change the language of existing text, select it and choose a language in the status bar.'
    }, Common.Views.LanguageDialog || {}))
});
