<?xml version="1.0" encoding="UTF-8"?>
<xsl:stylesheet version="1.0" xmlns:xsl="http://www.w3.org/1999/XSL/Transform" xmlns:frmwrk="Corel Framework Data">
  <xsl:output method="xml" encoding="UTF-8" indent="yes"/>
  <frmwrk:uiconfig><frmwrk:applicationInfo userConfiguration="true"/></frmwrk:uiconfig>
  <xsl:template match="node()|@*">
    <xsl:copy><xsl:apply-templates select="node()|@*"/></xsl:copy>
  </xsl:template>
  <xsl:template match="uiConfig/items">
    <xsl:copy>
      <xsl:apply-templates select="node()|@*"/>
      <itemData guid="e5d2b7a9-3c14-4f8e-a6d1-90b4c2f7a358" type="checkButton" check="*Docker('c3f9a1d4-8b27-4e6a-b0c5-52d7f4a8e913')" dynamicCategory="2cc24a3e-fe24-4708-9a74-9c75406eebcd" userCaption="Plantillas" noBmpOnMenu="true" enable="true"/>
      <itemData guid="7b1e6c2a-4f0d-4c55-9a53-1d2a8e6f9b01" type="wpfhost" hostedType="Addons\Plantillas\Plantillas.dll,Plantillas.PanelPlantillas" enable="true"/>
    </xsl:copy>
  </xsl:template>
  <xsl:template match="uiConfig/dockers">
    <xsl:copy>
      <xsl:apply-templates select="node()|@*"/>
      <dockerData guid="c3f9a1d4-8b27-4e6a-b0c5-52d7f4a8e913" userCaption="Plantillas" wantReturn="true" focusStyle="noThrow">
        <container>
          <item guidRef="7b1e6c2a-4f0d-4c55-9a53-1d2a8e6f9b01" dock="fill" margin="0,0,0,0"/>
        </container>
      </dockerData>
    </xsl:copy>
  </xsl:template>
</xsl:stylesheet>
